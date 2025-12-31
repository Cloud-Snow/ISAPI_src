using System;
using System.Runtime.InteropServices;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.Flighting;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("9C07D0DF-2972-4A91-8B60-B8A5A2522569")]
public sealed class QueryCompletionPersonalizationAnalysisJob : AnalyticsJobBase
{
	public const string AnalysisName = "QueryCompletionPersonalization";

	internal override ULSCat UlsCategory => ULSCat.msoulscat_SEARCH_Linguistics;

	internal override string AnalysisTypeName => "Microsoft.Ceres.SearchAnalytics.Analytics.QueryCompletionPersonalizationAnalysis.QueryCompletionPersonalizationAnalysis, Microsoft.Ceres.SearchAnalytics.Analytics, Version={0}, Culture=neutral, PublicKeyToken={1}";

	public QueryCompletionPersonalizationAnalysisJob()
	{
		SetAnalysisSchedule();
	}

	public QueryCompletionPersonalizationAnalysisJob(Guid ssaId, SPPersistedObject parent)
		: base(ssaId, "QueryCompletionPersonalization", parent)
	{
		SetAnalysisSchedule();
	}

	private void SetAnalysisSchedule()
	{
		TimeSpan interval = new TimeSpan(2, 0, 0);
		TimeSpan starttime = new TimeSpan(2, 0, 0);
		SetSchedule(interval, starttime, persist: false);
	}

	protected override void ExecuteInternal(IAnalysisEngineAgent analysisEngine)
	{
		if (!VariantConfiguration.IsFeatureEnabled(ExpFeatureId.QueryCompletionPersonalizationAnalysis))
		{
			ULS.SendTraceTag(4048354u, UlsCategory, ULSTraceLevel.Medium, "{0}: Job is disabled via flighting.", base.UlsPrefix);
		}
		else
		{
			ULS.SendTraceTag(4048355u, UlsCategory, ULSTraceLevel.High, "{0} Starting analysis.", base.UlsPrefix);
			base.ExecuteInternal(analysisEngine);
		}
	}
}
