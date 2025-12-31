using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class RebalancerConfiguration
{
	public static readonly string MoveThresholdPropertyName = "CrawlStoreImbalanceThreshold";

	public static readonly string MinImprovementPropertyName = "CrawlStoreMinimumImbalanceImprovement";

	public static readonly string MaxDocumentMovesPropertyName = "CrawlStoreMaximumRebalancingDocumentMoves";

	public static readonly string DocumentMovesPerSecondPropertyName = "CrawlStoreDocumentMovesPerSecond";

	public static readonly int DefaultMaxDocumentMoves = 30000000;

	public static readonly int DefaultStandardDeviationImbalanceThreshold = 1000000;

	public static readonly int DefaultMinimumDecreaseInStandardDeviation = 1;

	public static readonly int DefaultDocumentMovesPerSecond = 3000;

	public int MaxDocumentMoves;

	public int StandardDeviationImbalanceThreshold;

	public int MinimumDecreaseInStandardDeviation;

	public int EstimatedDocumentMovesPerSecond;

	public static Microsoft.Office.Server.Search.Administration.RebalancerConfiguration ReadFromRegistry(SearchServiceApplication ssa)
	{
		Microsoft.Office.Server.Search.Administration.RebalancerConfiguration rebalancerConfiguration = new Microsoft.Office.Server.Search.Administration.RebalancerConfiguration();
		if (ssa == null)
		{
			ULS.SendTraceTag(921747u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "RebalancerConfiguration.ReadFromRegistry: Null SSA was provided.  Returning default configuration.");
			return rebalancerConfiguration;
		}
		rebalancerConfiguration.MaxDocumentMoves = Microsoft.Office.Server.Search.Administration.RebalancerUtil.GetPropertyWriteDefaultIfNotFound(ssa, MaxDocumentMovesPropertyName, DefaultMaxDocumentMoves);
		rebalancerConfiguration.MinimumDecreaseInStandardDeviation = Microsoft.Office.Server.Search.Administration.RebalancerUtil.GetPropertyWriteDefaultIfNotFound(ssa, MinImprovementPropertyName, DefaultMinimumDecreaseInStandardDeviation);
		rebalancerConfiguration.StandardDeviationImbalanceThreshold = Microsoft.Office.Server.Search.Administration.RebalancerUtil.GetPropertyWriteDefaultIfNotFound(ssa, MoveThresholdPropertyName, DefaultStandardDeviationImbalanceThreshold);
		rebalancerConfiguration.EstimatedDocumentMovesPerSecond = Microsoft.Office.Server.Search.Administration.RebalancerUtil.GetPropertyWriteDefaultIfNotFound(ssa, DocumentMovesPerSecondPropertyName, DefaultDocumentMovesPerSecond);
		return rebalancerConfiguration;
	}
}
