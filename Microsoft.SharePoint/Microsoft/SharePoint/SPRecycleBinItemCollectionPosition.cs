using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Stores information about the state that is required to get the next page of data for a recycle bin view.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPRecycleBinItemCollectionPosition
{
	private static SPRecycleBinItemCollectionPosition m_FirstPage = new SPRecycleBinItemCollectionPosition(null);

	private string m_pagingInfo;

	/// <summary>Gets the first page in a paged view of the recycle bin.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRecycleBinItemCollectionPosition" /> object that represents the first page.</returns>
	public static SPRecycleBinItemCollectionPosition FirstPage => m_FirstPage;

	/// <summary>Gets paging information that is used to generate the next page of data.</summary>
	/// <returns>A string that contains the paging information.</returns>
	public string PagingInfo => m_pagingInfo;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPRecycleBinItemCollectionPosition" /> class.</summary>
	/// <param name="pagingInfo">A string that contains paging information that is used to generate the next page of data.</param>
	public SPRecycleBinItemCollectionPosition(string pagingInfo)
	{
		m_pagingInfo = pagingInfo;
	}
}
