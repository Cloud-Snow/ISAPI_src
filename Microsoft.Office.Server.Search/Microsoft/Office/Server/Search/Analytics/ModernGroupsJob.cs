using System;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("1A84F1A3-C17A-47A0-8827-1FFBA46699CF")]
public sealed class ModernGroupsJob : AnalyticsJobBase
{
	private const int DaysToProcess = 14;

	private const string StartDateConfigKey = "StartDate";

	private const string EndDateConfigKey = "EndDate";

	public const string AnalysisName = "ModernGroups";

	internal override string AnalysisTypeName => "Microsoft.Ceres.SearchAnalytics.Analytics.ModernGroups.ModernGroups, Microsoft.Ceres.SearchAnalytics.Analytics, Version={0}, Culture=neutral, PublicKeyToken={1}";

	public ModernGroupsJob()
	{
		SetAnalysisSchedule();
	}

	public ModernGroupsJob(Guid ssaId, SPPersistedObject parent)
		: base(ssaId, "ModernGroups", parent)
	{
		SetAnalysisSchedule();
	}

	private void SetAnalysisSchedule()
	{
		TimeSpan interval = TimeSpan.FromDays(1.0);
		TimeSpan starttime = TimeSpan.FromHours(1.0);
		SetSchedule(interval, starttime, persist: false);
		FailureModel.RetriesBeforeClearCache = 3;
	}
}
