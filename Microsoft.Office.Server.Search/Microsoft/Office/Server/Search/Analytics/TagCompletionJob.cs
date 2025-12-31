using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Microsoft.Ceres.Flighting;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("C1A5A82A-AC38-401B-811B-CAB0CCB838C4")]
public sealed class TagCompletionJob : AnalyticsJobBase
{
	private const int IntervalInMinutes = 120;

	private const int StartTimeInHours = 1;

	public const string AnalysisName = "TagCompletion";

	internal override string AnalysisTypeName => "Microsoft.Ceres.SearchAnalytics.Analytics.TagCompletion.TagCompletionAnalysis, Microsoft.Ceres.SearchAnalytics.Analytics, Version={0}, Culture=neutral, PublicKeyToken={1}";

	public TagCompletionJob()
	{
		SetAnalysisSchedule();
	}

	public TagCompletionJob(Guid ssaId, SPPersistedObject parent)
		: base(ssaId, "TagCompletion", parent)
	{
		SetAnalysisSchedule();
	}

	private void SetAnalysisSchedule()
	{
		TimeSpan interval = TimeSpan.FromMinutes(120.0);
		TimeSpan starttime = TimeSpan.FromHours(1.0);
		SetSchedule(interval, starttime, persist: false);
	}

	internal override bool CanStart()
	{
		List<Tuple<string, bool>> list = new List<Tuple<string, bool>>();
		list.Add(new Tuple<string, bool>("Tags", VariantConfigurationCache.IsFeatureEnabled(ExpFeatureId.Tags)));
		List<Tuple<string, bool>> deps = list;
		return HasAnyOfDependenciesRunSinceLastSchedule(deps);
	}
}
