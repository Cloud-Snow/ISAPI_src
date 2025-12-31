using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Maintains information about the user of a Web Part Page and the amount of space the user is consuming in bytes.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPUserStorage
{
	private long m_length;

	private string m_userName;

	private int m_userId;

	/// <summary>Gets the number of bytes that the user is consuming through his or her personalization information for Web Parts on a page.</summary>
	/// <returns>A 64-bit integer that indicates the number of bytes.</returns>
	public long Length => m_length;

	/// <summary>Gets the user name of the user associated with the storage object.</summary>
	/// <returns>A string that contains the user name.</returns>
	public string UserName => m_userName;

	/// <summary>Gets the ID of the user associated with the storage object.</summary>
	/// <returns>A 32-bit integer that specifies the ID.</returns>
	public int UserId => m_userId;

	internal SPUserStorage(long length, string userName, int userId)
	{
		m_length = length;
		m_userName = userName;
		m_userId = userId;
	}
}
