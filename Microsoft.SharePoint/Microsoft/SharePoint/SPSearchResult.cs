using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>This class is deprecated. For Search, use the Execute method of the <see cref="T:Microsoft.SharePoint.Search.Query.KeywordQuery" /> class or the <see cref="T:Microsoft.SharePoint.Search.Query.FullTextSqlQuery" /> class. Represents the item returned as a result of a search performed on a list, document library, or site. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPSearchResult
{
	private string m_strTitle;

	private string m_strUrl;

	private string m_strListTitle;

	private string m_strListIconUrl;

	private string m_strModifiedBy;

	private string m_strModifiedByUrl;

	private DateTime m_dateLastModified;

	private int m_cbSize;

	/// <summary>Deprecated. Gets the display name for the item. </summary>
	/// <returns>A string that contains the display name.</returns>
	public string Title => m_strTitle;

	/// <summary>Deprecated. Gets the name of the list that contains the item. </summary>
	/// <returns>A string that contains the list name.</returns>
	public string ListName => m_strListTitle;

	/// <summary>Deprecated. Gets the URL of the icon corresponding to the item. </summary>
	/// <returns>A string that contains the URL of the icon.</returns>
	public string IconUrl => m_strListIconUrl;

	/// <summary>Deprecated. Gets the URL of the display form for the item.</summary>
	/// <returns>A string that contains the URL.</returns>
	public string Url => m_strUrl;

	/// <summary>Deprecated. Gets the name of the user who last modified the item specified by title. </summary>
	/// <returns>A string that contains the user name.</returns>
	public string ModifiedBy => m_strModifiedBy;

	/// <summary>Deprecated. Gets the name of the user who last modified the item specified by the URL of its display form. </summary>
	/// <returns>A string that contains the user name.</returns>
	public string ModifiedByUrl => m_strModifiedByUrl;

	/// <summary>Deprecated. Gets the time stamp that indicates when the item was last modified. </summary>
	/// <returns>A System.DateTime object that indicates when the item was last modified.</returns>
	public DateTime DateLastModified => m_dateLastModified;

	/// <summary>Deprecated. Gets the size of the item if it is a file in a document library. </summary>
	/// <returns>A 32-bit integer that indicates the size.</returns>
	public int Size => m_cbSize;

	internal SPSearchResult(string strTitle, string strUrl, string strListTitle, string strListIconUrl, string strModifiedByTitle, string strModifiedByUrl, DateTime dateLastModified, int cbSize)
	{
		m_strTitle = strTitle;
		m_strUrl = strUrl;
		m_strListTitle = strListTitle;
		m_strListIconUrl = strListIconUrl;
		m_strModifiedBy = strModifiedByTitle;
		m_strModifiedByUrl = strModifiedByUrl;
		m_dateLastModified = dateLastModified;
		m_cbSize = cbSize;
		if (m_strTitle == null || m_strTitle.Length == 0)
		{
			m_strTitle = " ";
		}
		if (m_strUrl == null || m_strUrl.Length == 0)
		{
			m_strUrl = " ";
		}
		if (m_strListTitle == null || m_strListTitle.Length == 0)
		{
			m_strListTitle = " ";
		}
		if (m_strModifiedBy == null || m_strModifiedBy.Length == 0)
		{
			m_strModifiedBy = " ";
		}
		if (m_strModifiedByUrl == null || m_strModifiedByUrl.Length == 0)
		{
			m_strModifiedByUrl = " ";
		}
	}
}
