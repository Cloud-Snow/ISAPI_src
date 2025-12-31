using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a copy destination for a document on a SharePoint Web site. </summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPCopyDestination
{
	private SPCopyDestinationCollection m_locColl;

	private string m_url;

	private int m_modifiedById;

	private int m_createdById;

	private Guid m_id;

	private SPCopyDestinationType m_type;

	private string m_comment;

	/// <summary>Gets or sets the full URL of the copy destination.</summary>
	/// <returns>A string that represents the URL.</returns>
	public string Url
	{
		get
		{
			return m_url;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			SPCopy.EnsureValidUrl(value);
			SPCopy.SplitCopyDestUrl(m_url, out var _, out var _);
			m_url = value;
			OnModification();
		}
	}

	/// <summary>Gets the file name used when copying to the copy destination, usually the same name as the source file.</summary>
	/// <returns>A string that represents the name.</returns>
	public string LeafName
	{
		get
		{
			string dirName = null;
			string leafName = null;
			SPCopy.SplitCopyDestUrl(m_url, out dirName, out leafName);
			return leafName;
		}
	}

	/// <summary>Gets the URL of the folder into which the item associated with the copy destination is copied.</summary>
	/// <returns>A string that represents the URL.</returns>
	public string FolderUrl
	{
		get
		{
			SPCopy.SplitCopyDestUrl(m_url, out var dirName, out var _);
			return dirName;
		}
	}

	/// <summary>Gets or sets the way that the update prompt is displayed when managing the copy destination. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPCopyDestinationType" /> value that indicates the copy behavior; either "Ignore," "None," "No Update," or "Update." </returns>
	public SPCopyDestinationType Type
	{
		get
		{
			return m_type;
		}
		set
		{
			m_type = value;
			OnModification();
		}
	}

	/// <summary>Gets the user ID of the user who last modified the <see cref="T:Microsoft.SharePoint.SPCopyDestination" /> object.</summary>
	/// <returns>A 32-bit integer that specifies the user ID.</returns>
	public int ModifiedBy => m_modifiedById;

	/// <summary>Gets the user ID of the user who created the document.</summary>
	/// <returns>A 32-bit integer that specifies the user ID.</returns>
	public int CreatedBy => m_createdById;

	/// <summary>Gets the GUID of the <see cref="T:Microsoft.SharePoint.SPCopyDestination" /> object.</summary>
	/// <returns>A System.Guid object that contains the GUID.</returns>
	public Guid Id => m_id;

	/// <summary>If the copy destination requires check out, gets or sets a check-in comment for the new version.</summary>
	/// <returns>A string that represents the text of the comment.</returns>
	public string Comment
	{
		get
		{
			return m_comment;
		}
		set
		{
			m_comment = value;
			OnModification();
		}
	}

	/// <summary>Gets the collection of copy destinations associated with a document.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPCopyDestinationCollection" /> object that represents the collection of copy destinations.</returns>
	public SPCopyDestinationCollection Collection => m_locColl;

	private SPCopyDestination()
	{
	}

	internal SPCopyDestination(SPCopyDestinationCollection coll, string url, Guid id, SPCopyDestinationType t, string com, int cb, int mb)
	{
		if (url == null || url.Length == 0)
		{
			throw new ArgumentException();
		}
		SPCopy.EnsureValidUrl(url);
		m_url = url;
		m_id = id;
		m_comment = com;
		m_type = t;
		m_locColl = coll;
		m_modifiedById = mb;
		m_createdById = cb;
	}

	private void OnModification()
	{
		SPWeb web = m_locColl.ParentListItem.ParentList.Lists.Web;
		m_modifiedById = web.CurrentUser.ID;
		m_locColl.MakeDirty();
	}
}
