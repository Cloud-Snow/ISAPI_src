using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("E37DF25A-FFCA-4E69-9CD7-5BE2C436305A")]
public sealed class Doc2DocRecommendationsJob : AnalyticsJobBase
{
	private const int IntervalInMinutes = 720;

	private const int StartTimeInHours = 2;

	public const string AnalysisName = "Doc2DocRecommendations";

	internal override string AnalysisTypeName => "Microsoft.Ceres.SearchAnalytics.Analytics.Doc2DocRecommendations.Doc2DocRecommendationsAnalysis, Microsoft.Ceres.SearchAnalytics.Analytics, Version={0}, Culture=neutral, PublicKeyToken={1}";

	public Doc2DocRecommendationsJob()
	{
		SetAnalysisSchedule();
	}

	public Doc2DocRecommendationsJob(Guid ssaId, SPPersistedObject parent)
		: base(ssaId, "Doc2DocRecommendations", parent)
	{
		SetAnalysisSchedule();
	}

	private void SetAnalysisSchedule()
	{
		TimeSpan interval = TimeSpan.FromMinutes(720.0);
		TimeSpan starttime = TimeSpan.FromHours(2.0);
		SetSchedule(interval, starttime, persist: false);
	}

	internal override bool CanStart()
	{
		List<Tuple<string, bool>> list = new List<Tuple<string, bool>>();
		list.Add(new Tuple<string, bool>("SignalStoreInput", item2: true));
		List<Tuple<string, bool>> deps = list;
		return HasAnyOfDependenciesRunSinceLastSchedule(deps);
	}
}
