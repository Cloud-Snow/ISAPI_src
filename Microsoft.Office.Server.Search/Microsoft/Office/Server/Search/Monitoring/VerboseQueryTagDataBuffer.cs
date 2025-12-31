using System;

namespace Microsoft.Office.Server.Search.Monitoring;

internal class VerboseQueryTagDataBuffer : DataBuffer
{
	public Microsoft.Office.Server.Search.Monitoring.QueryTags Tags = new Microsoft.Office.Server.Search.Monitoring.QueryTags();

	public Guid CorrelationId;

	public Guid ParentCorrelationId;

	public string QueryId;

	public string FederatedSourceId;

	public string QueryRuleName;

	internal bool PersistBuffer { get; set; }

	public VerboseQueryTagDataBuffer()
	{
		PersistBuffer = false;
	}
}
