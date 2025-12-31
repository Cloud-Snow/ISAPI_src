namespace Microsoft.Office.Server.Search.Administration.Topology;

public interface IContentProcessingComponent
{
	string EndPointAddress { get; set; }

	string ServiceTenant { get; set; }

	string ContentFarmId { get; set; }

	string FarmId { get; set; }

	string NumberOfFlows { get; set; }

	string TestId { get; set; }

	bool SsaPaused { get; set; }
}
