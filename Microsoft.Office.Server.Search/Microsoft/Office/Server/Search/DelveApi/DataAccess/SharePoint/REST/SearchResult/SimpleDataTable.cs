using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult;

[DataContract]
internal sealed class SimpleDataTable
{
	[DataMember(Name = "Rows")]
	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonArrayWrapper<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataRow> RowsWrapper { get; set; }

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.SimpleDataRow[] Rows
	{
		get
		{
			if (RowsWrapper == null)
			{
				return null;
			}
			return RowsWrapper.Array;
		}
	}
}
