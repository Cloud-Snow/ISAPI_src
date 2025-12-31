using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>  Represents a checked-out file in a document library or workspace.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPCheckedOutFile
{
	private readonly SPWeb m_web;

	private readonly SPDocumentLibrary m_list;

	private readonly string m_dirName;

	private readonly string m_leafName;

	private readonly int m_listItemId;

	private readonly int m_checkedOutById;

	private readonly string m_checkedOutByName;

	private readonly string m_checkedOutByEmail;

	private readonly DateTime m_timeLastModified;

	private readonly long m_length;

	private SPUser m_checkedOutBy;

	private string m_imageUrl;

	/// <summary>  Returns the Uniform Resource Locator (URL) string of the checked-out file.</summary>
	public string Url
	{
		get
		{
			if (m_dirName.Length == 0)
			{
				return m_leafName;
			}
			return m_dirName + "/" + m_leafName;
		}
	}

	/// <summary>  Returns the user name of the account used to check out the file.</summary>
	public string DirName => m_dirName;

	/// <summary>  Returns the leaf name of the checked-out file.</summary>
	public string LeafName => m_leafName;

	/// <summary>  Returns the list item value of the checked-out file.</summary>
	public int ListItemId => m_listItemId;

	/// <summary>  Returns the user name of the account used to check out the file.</summary>
	public SPUser CheckedOutBy
	{
		get
		{
			if (m_checkedOutBy != null)
			{
				return m_checkedOutBy;
			}
			m_checkedOutBy = m_web.SiteUsers.GetByID(m_checkedOutById);
			return m_checkedOutBy;
		}
	}

	/// <summary>  Returns the user ID of the account used to check out the file.</summary>
	public int CheckedOutById => m_checkedOutById;

	/// <summary>  Returns the name of the account used to check out the file.</summary>
	public string CheckedOutByName => m_checkedOutByName;

	/// <summary>  Returns the email address of the account used to check out the file.</summary>
	public string CheckedOutByEmail => m_checkedOutByEmail;

	/// <summary>  Returns the last-modified time of the checked-out file.</summary>
	public DateTime TimeLastModified => m_timeLastModified;

	/// <summary>  Returns the file length of the checked-out file.</summary>
	public long Length => m_length;

	/// <summary>  Returns the site's URL of the checked-out file.</summary>
	public string ImageUrl
	{
		get
		{
			if (m_imageUrl != null)
			{
				return m_imageUrl;
			}
			m_imageUrl = SPUtility.GetImagesRoot(m_web.Site) + SPUtility.MapToIcon(m_web, LeafName, string.Empty);
			return m_imageUrl;
		}
	}

	private SPFile File => new SPFile(m_web, Url);

	internal SPCheckedOutFile(SPWeb web, SPDocumentLibrary list, string dirName, string leafName, int listItemId, int checkedOutById, string checkedOutByName, string checkedOutByEmail, DateTime timeLastModified, long length)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		if (string.IsNullOrEmpty(dirName))
		{
			throw new ArgumentException(SPUtility.GetStringNullOrEmptyMessage("dirName"));
		}
		if (leafName == null || leafName.Length == 0)
		{
			throw new ArgumentException(SPUtility.GetStringNullOrEmptyMessage("leafName"));
		}
		if (listItemId <= 0)
		{
			throw new ArgumentOutOfRangeException("listItemId");
		}
		if (string.IsNullOrEmpty(checkedOutByName))
		{
			throw new ArgumentException(SPUtility.GetStringNullOrEmptyMessage("checkedOutByName"));
		}
		if (checkedOutByEmail == null)
		{
			checkedOutByEmail = string.Empty;
		}
		m_web = web;
		m_list = list;
		m_dirName = dirName;
		m_leafName = leafName;
		m_listItemId = listItemId;
		m_checkedOutById = checkedOutById;
		m_checkedOutByName = checkedOutByName;
		m_checkedOutByEmail = checkedOutByEmail;
		m_timeLastModified = timeLastModified;
		m_length = length;
	}

	/// <summary>  Deletes the checked-out file from the site.</summary>
	public void Delete()
	{
		File.Delete();
		m_list.m_checkedOutFiles = null;
	}

	/// <summary>  Instructs the site that another user account is taking over control of a currently checked-out file.</summary>
	public void TakeOverCheckOut()
	{
		m_list.TakeOverCheckedOutFile(Url);
	}
}
