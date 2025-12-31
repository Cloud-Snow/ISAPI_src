using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Microsoft.Ceres.SearchCore.TenantMapping;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.TenantMapping;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("1F3ADCA4-7B52-4FC0-AB6E-5297DA8014B3")]
public sealed class ExternalContentJob : AnalyticsJobBase
{
	private const int IntervalInMinutes = 360;

	private const int StartTimeInHours = 5;

	public const string AnalysisName = "ExternalContent";

	internal override string AnalysisTypeName => "Microsoft.Ceres.SearchAnalytics.Analytics.ExternalContent.ExternalContent, Microsoft.Ceres.SearchAnalytics.Analytics, Version={0}, Culture=neutral, PublicKeyToken={1}";

	public ExternalContentJob()
	{
		SetAnalysisSchedule();
	}

	public ExternalContentJob(Guid ssaId, SPPersistedObject parent)
		: base(ssaId, "ExternalContent", parent)
	{
		SetAnalysisSchedule();
	}

	private void SetAnalysisSchedule()
	{
		TimeSpan interval = TimeSpan.FromMinutes(360.0);
		TimeSpan starttime = TimeSpan.FromHours(5.0);
		SetSchedule(interval, starttime, persist: false);
		FailureModel.RetriesBeforeClearCache = 3;
	}

	internal override void PreStartTasks()
	{
		base.PreStartTasks();
		Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor ssa = new Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName));
		Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration("ExternalContent");
		ITenantDatabaseRepository tenantRepository = Microsoft.Office.Server.Search.TenantMapping.DatabaseHelper.GetTenantRepository(ssa);
		analysisConfiguration["TenantRefeedList"] = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetPendingTenantIdsForRefeed(tenantRepository, "ExternalContent");
	}

	internal override void OnAnalysisCompleted()
	{
		base.OnAnalysisCompleted();
		Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration("ExternalContent");
		if (analysisConfiguration.ContainsKey("TenantRefeedList"))
		{
			Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor ssa = new Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName));
			ITenantDatabaseRepository tenantRepository = Microsoft.Office.Server.Search.TenantMapping.DatabaseHelper.GetTenantRepository(ssa);
			string tenants = analysisConfiguration["TenantRefeedList"];
			Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.ClearTenantsFromRefeedList(tenantRepository, "ExternalContent", tenants);
		}
	}
}
