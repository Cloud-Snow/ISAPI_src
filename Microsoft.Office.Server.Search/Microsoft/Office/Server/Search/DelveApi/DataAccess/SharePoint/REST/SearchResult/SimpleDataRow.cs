using System.Globalization;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult;

[DataContract]
internal sealed class SimpleDataRow
{
	[DataMember(Name = "Cells")]
	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonArrayWrapper<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue> FieldsWrapper { get; set; }

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[] Fields => FieldsWrapper.Array;

	public override string ToString()
	{
		if (FieldsWrapper == null)
		{
			return "SimpleDataRow: Null FieldsWrapper";
		}
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.KeyValue[] array = FieldsWrapper.Array;
		if (array == null)
		{
			return "SimpleDataRow: Null Array";
		}
		int num = array.Length;
		return string.Format(CultureInfo.InvariantCulture, "SimpleDataRow: {0} field{1}", new object[2]
		{
			num,
			(num == 1) ? string.Empty : "s"
		});
	}
}
