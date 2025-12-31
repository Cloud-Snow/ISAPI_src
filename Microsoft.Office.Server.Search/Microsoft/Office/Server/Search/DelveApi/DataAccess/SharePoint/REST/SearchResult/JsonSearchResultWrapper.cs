using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult;

[DataContract]
internal sealed class JsonSearchResultWrapper
{
	[DataMember]
	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonSearchResult query { get; set; }

	[DataMember]
	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonSearchResult postquery { get; set; }
}
