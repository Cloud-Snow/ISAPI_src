using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult;

[DataContract(Namespace = "http://schemas.microsoft.com/ado/2007/08/dataservices")]
internal sealed class JsonRelevantResults
{
	[DataMember(Name = "Table")]
	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataTable table;

	[DataMember(Name = "TotalRows")]
	private int totalRows;

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataTable Table => table;

	public int TotalRows => totalRows;
}
