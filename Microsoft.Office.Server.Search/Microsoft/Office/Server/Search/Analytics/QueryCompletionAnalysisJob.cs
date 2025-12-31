using System;
using System.Runtime.InteropServices;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.Flighting;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("6FF3E024-A270-46C2-A724-35E3FC48D492")]
public sealed class QueryCompletionAnalysisJob : AnalyticsJobBase
{
	public const string AnalysisName = "QueryCompletionAnalysis";

	internal override ULSCat UlsCategory => ULSCat.msoulscat_SEARCH_Linguistics;

	internal override string AnalysisTypeName => "Microsoft.Ceres.SearchAnalytics.Analytics.QueryCompletionAnalysis.QueryCompletionAnalysis, Microsoft.Ceres.SearchAnalytics.Analytics, Version={0}, Culture=neutral, PublicKeyToken={1}";

	public QueryCompletionAnalysisJob()
	{
		SetAnalysisSchedule();
	}

	public QueryCompletionAnalysisJob(Guid ssaId, SPPersistedObject parent)
		: base(ssaId, "QueryCompletionAnalysis", parent)
	{
		SetAnalysisSchedule();
	}

	private void SetAnalysisSchedule()
	{
		TimeSpan interval = new TimeSpan(2, 0, 0);
		TimeSpan starttime = new TimeSpan(1, 0, 0);
		SetSchedule(interval, starttime, persist: false);
	}

	protected override void ExecuteInternal(IAnalysisEngineAgent analysisEngine)
	{
		if (!VariantConfiguration.IsFeatureEnabled(ExpFeatureId.QueryCompletionAnalysisTimerJob))
		{
			ULS.SendTraceTag(3678428u, UlsCategory, ULSTraceLevel.Medium, "{0}: Job is disabled via flighting.", base.UlsPrefix);
		}
		else
		{
			ULS.SendTraceTag(3678429u, UlsCategory, ULSTraceLevel.High, "{0} Starting analysis.", base.UlsPrefix);
			base.ExecuteInternal(analysisEngine);
		}
	}
}
