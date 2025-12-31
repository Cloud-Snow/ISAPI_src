namespace Microsoft.Office.Server.Search.Administration;

internal struct TopologyTimerJobStatus
{
	public Microsoft.Office.Server.Search.Administration.TopologyTimerJobState state;

	public int progress;

	public string failureMessage;
}
