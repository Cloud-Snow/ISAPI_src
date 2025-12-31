namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class ContentPushSettings : IContentProcessingComponent
{
	public string EndPointAddress { get; set; }

	public string ServiceTenant { get; set; }

	public string ContentFarmId { get; set; }

	public string FarmId { get; set; }

	public string NumberOfFlows { get; set; }

	public string TestId { get; set; }

	public bool SsaPaused { get; set; }
}
