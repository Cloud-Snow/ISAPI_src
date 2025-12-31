using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Deprecated. For Search, use the Execute method of the <see cref="T:Microsoft.SharePoint.Search.Query.KeywordQuery" /> class or the <see cref="T:Microsoft.SharePoint.Search.Query.FullTextSqlQuery" /> class. Supports paging through the results of a search and storing the state that is required to get the next page of data. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPSearchResultCollectionPosition
{
	private string m_strPagingArgs;

	/// <summary>Deprecated. Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPSearchResultCollectionPosition" /> class.</summary>
	/// <param name="PagingPosition">A string that specifies the position in the paged view of the search results.</param>
	public SPSearchResultCollectionPosition(string PagingPosition)
	{
		m_strPagingArgs = PagingPosition;
	}

	/// <summary>Deprecated. Returns the position in the paged view of the search results. </summary>
	/// <returns>A string that contains the position.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return m_strPagingArgs;
	}
}
