namespace Microsoft.Office.Server.Search.Monitoring;

internal class AggregatedQueryTagDataBuffer : DataBuffer
{
	public Microsoft.Office.Server.Search.Monitoring.QueryTags Tags = new Microsoft.Office.Server.Search.Monitoring.QueryTags();

	public int NumQueries;
}
