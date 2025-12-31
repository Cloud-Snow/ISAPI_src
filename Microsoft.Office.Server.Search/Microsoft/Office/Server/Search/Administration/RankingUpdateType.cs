namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Defines the different ranking update types the search component performs. </summary>
public enum RankingUpdateType
{
	/// <summary>The full ranking computation is updated. </summary>
	FullUpdate = 0,
	/// <summary />
	QueryIndependentRankRefresh = 2
}
