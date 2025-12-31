using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.SharePoint;

namespace Microsoft.Office.DocumentManagement.DocumentSets;

/// <summary>Represents metadata that is associated with a major or minor version of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSet" /> object and its files.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class DocumentSetVersion
{
	private const int COMMENTS_MAX_LENGH = 1023;

	private DocumentSetVersionCollection m_parentCollection;

	private string m_strLabel;

	private bool m_isLastMajor;

	private DateTime m_dtCreated;

	private string m_strCreatedBy;

	private string m_comments;

	private List<DocumentSetVersionField> m_fields;

	private List<DocumentSetVersionItem> m_contents;

	/// <summary>Gets the version label of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersion" /> snapshot.</summary>
	/// <returns>The version label of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersion" /> snapshot.</returns>
	public string VersionLabel => m_strLabel;

	/// <summary>Gets a value that indicates whether the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersion" /> object represents the last major versions, or the latest available.</summary>
	/// <returns>true if the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersion" /> object represents the latest major versions; false if it represents the latest available versions (including minor).</returns>
	public bool IsLastMajor => m_isLastMajor;

	/// <summary>Gets the date and time of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersion" /> snapshot creation.</summary>
	/// <returns>The date and time of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersion" /> snapshot creation.</returns>
	public DateTime Created => m_dtCreated;

	/// <summary>Gets the logon for the user who created the snapshot.</summary>
	/// <returns>The logon for the user who created the snapshot.</returns>
	public string CreatedBy => m_strCreatedBy;

	/// <summary>Gets comments about the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersion" /> snapshot.</summary>
	/// <returns>The comments about the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersion" /> snapshot.</returns>
	public string Comments => m_comments;

	/// <summary>Gets the parent collection of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersion" /> snapshot.</summary>
	/// <returns>The parent collection of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersion" /> snapshot.</returns>
	public DocumentSetVersionCollection ParentCollection => m_parentCollection;

	internal List<DocumentSetVersionField> Fields
	{
		get
		{
			if (m_fields == null)
			{
				m_fields = new List<DocumentSetVersionField>();
			}
			return m_fields;
		}
		set
		{
			m_fields = value;
		}
	}

	internal List<DocumentSetVersionItem> Contents
	{
		get
		{
			if (m_contents == null)
			{
				m_contents = new List<DocumentSetVersionItem>();
			}
			return m_contents;
		}
		set
		{
			m_contents = value;
		}
	}

	internal DocumentSetVersion(DocumentSetVersionCollection parent, string label, string comments, bool isLastMajor, DateTime createdOn, string createdByUserName)
	{
		if (parent == null)
		{
			throw new ArgumentNullException("parent");
		}
		if (string.IsNullOrEmpty(label))
		{
			throw new ArgumentNullException("label");
		}
		if (parent.Contains(label))
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetVersion_DuplicateSnapshotException, CultureInfo.CurrentUICulture), new object[1] { label }), "label");
		}
		if (!string.IsNullOrEmpty(comments) && comments.Length > 1023)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetVersion_CommentsLengthException, CultureInfo.CurrentUICulture), new object[2] { comments.Length, 1023 }));
		}
		if (string.IsNullOrEmpty(createdByUserName))
		{
			throw new ArgumentNullException("createdByUserName");
		}
		m_parentCollection = parent;
		m_strLabel = label;
		m_comments = comments;
		m_isLastMajor = isLastMajor;
		if (createdOn.Kind == DateTimeKind.Local)
		{
			m_dtCreated = createdOn.ToUniversalTime();
		}
		else
		{
			m_dtCreated = createdOn;
		}
		m_strCreatedBy = createdByUserName;
	}

	/// <summary>Deletes this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersion" /> object from the parent <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersionCollection" /> object.</summary>
	public void Delete()
	{
		ParentCollection.Delete(VersionLabel);
		m_parentCollection = null;
		m_strLabel = null;
		m_isLastMajor = false;
		m_dtCreated = DateTime.MinValue;
		m_strCreatedBy = null;
		m_comments = null;
		m_fields = null;
		m_contents = null;
	}

	/// <summary>Creates a list of the metadata fields of the top-level (root) folder of the document set.</summary>
	/// <returns>A list of the metadata fields of the root folder of the document set.</returns>
	public List<DocumentSetVersionField> GetDisplayFields()
	{
		SPField sPField = null;
		for (int i = 0; i < Fields.Count; i++)
		{
			DocumentSetVersionField value = Fields[i];
			if (value.IsFieldFound)
			{
				try
				{
					sPField = ParentCollection.Folder.Item.Fields[value.Id];
					value.Title = sPField.Title;
					if (sPField.Type == SPFieldType.DateTime && value.Value != null)
					{
						DateTime dateTime = DateTime.SpecifyKind((DateTime)value.Value, DateTimeKind.Local).ToUniversalTime();
						value.FormattedValue = sPField.GetFieldValueAsHtml(dateTime);
					}
					else
					{
						value.FormattedValue = sPField.GetFieldValueAsHtml(value.Value);
					}
				}
				catch (ArgumentException)
				{
					value.IsFieldFound = false;
				}
			}
			Fields[i] = value;
		}
		return Fields;
	}

	/// <summary>Creates an object that lists the contents included in the current version of this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</summary>
	/// <returns>The contents of the current version of the associated <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</returns>
	public List<DocumentSetVersionItem> GetDisplayContents()
	{
		SPListItem sPListItem = null;
		for (int i = 0; i < Contents.Count; i++)
		{
			DocumentSetVersionItem value = Contents[i];
			ContentItem contentItem = ParentCollection.Items[value.InternalId];
			if (value.IsItemFound)
			{
				try
				{
					sPListItem = contentItem.Item;
					value.Title = Path.GetFileNameWithoutExtension(sPListItem.Name);
					value.ItemUrl = sPListItem.Url;
				}
				catch
				{
					value.IsItemFound = false;
				}
			}
			Contents[i] = value;
		}
		return Contents;
	}
}
