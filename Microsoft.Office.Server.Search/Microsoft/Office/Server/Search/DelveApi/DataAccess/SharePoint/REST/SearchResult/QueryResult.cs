using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult;

[DataContract]
internal sealed class QueryResult
{
	[DataMember(Name = "RelevantResults")]
	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonRelevantResults relevantResults;

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonRelevantResults RelevantResults => relevantResults;
}
