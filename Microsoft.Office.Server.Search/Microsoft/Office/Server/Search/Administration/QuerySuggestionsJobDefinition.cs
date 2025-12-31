using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Ceres.ContentEngine.ComponentClient;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.Evaluation.Services;
using Microsoft.Ceres.Flighting;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.lib.OM.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("401F0D58-F594-4D57-9B96-8E88AD101CA8")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class QuerySuggestionsJobDefinition : Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase
{
	internal class PersistedQuerySuggestionsSettings : SPPersistedObject
	{
		[Persisted]
		private long lastCheckedAsTicks;

		private static readonly DateTime InitialLastChecked = new DateTime(1754, 1, 1, 0, 0, 0, DateTimeKind.Utc);

		public DateTime LastChecked
		{
			get
			{
				DateTime result = new DateTime(lastCheckedAsTicks);
				if (lastCheckedAsTicks == 0)
				{
					return InitialLastChecked;
				}
				return result;
			}
			set
			{
				lastCheckedAsTicks = value.Ticks;
			}
		}

		public PersistedQuerySuggestionsSettings()
		{
		}

		public PersistedQuerySuggestionsSettings(string name, SPPersistedObject parent, Guid id)
			: base(name, parent, id)
		{
		}
	}

	private const string FeatureName = "QuerySuggestionsDictionaries";

	private static readonly string JobName = Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.QuerySuggestionsJobDefinition_Title);

	private List<Microsoft.Office.Server.Search.Administration.IQuerySuggestionProvider> providers = new List<Microsoft.Office.Server.Search.Administration.IQuerySuggestionProvider>();

	private bool providersRegistered;

	public override string DisplayName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QuerySuggestionsJobDefinition_Title);

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QuerySuggestionsJobDefinition_Description);

	public QuerySuggestionsJobDefinition()
	{
	}

	public QuerySuggestionsJobDefinition(SearchServiceApplication application)
		: base(GetJobName(application), GetJobTitle(application), application, Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetServer(application))
	{
	}

	public static Microsoft.Office.Server.Search.Administration.QuerySuggestionsJobDefinition GetJob(SearchServiceApplication application)
	{
		return Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetJob<Microsoft.Office.Server.Search.Administration.QuerySuggestionsJobDefinition>(GetJobName(application));
	}

	private static string GetJobName(SPPersistedObject application)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0} for Search Application {1}.", new object[2] { JobName, application.Id });
	}

	private static string GetJobTitle(SPPersistedObject application)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0} for Search Application {1}.", new object[2] { JobName, application.DisplayName });
	}

	protected override void SetSchedule()
	{
		base.Schedule = new SPDailySchedule
		{
			BeginHour = 3,
			BeginMinute = 0,
			EndHour = 6,
			EndMinute = 0
		};
	}

	public override void Delete()
	{
		PersistedQuerySuggestionsSettings child = base.SearchApplication.GetChild<PersistedQuerySuggestionsSettings>(base.Name);
		if (child != null)
		{
			child.Delete();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3678421u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Deleted persisted settings for the timer job QuerySuggestionsJobDefinition.");
		}
		base.Delete();
	}

	private void RegisterQuerySuggestionProviders()
	{
		providers.Add(new Microsoft.Office.Server.Search.lib.OM.Administration.QueryLogsQuerySuggestionProvider());
		foreach (Microsoft.Office.Server.Search.Administration.IQuerySuggestionProvider provider in providers)
		{
			provider.Configure(base.SearchApplication);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3678422u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Registered query suggestion provider: {0}.", provider.GetDictionaryName());
		}
	}

	protected override void ExecuteTimerJob()
	{
		//IL_0149: Unknown result type (might be due to invalid IL or missing references)
		//IL_014f: Expected O, but got Unknown
		bool flag = VariantConfiguration.IsFeatureEnabled(ExpFeatureId.QuerySuggestionsTimerJob);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3678423u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Query, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "QuerySuggestionsJobDefinition: Enabled: {0}", flag);
		if (!flag)
		{
			return;
		}
		if (!providersRegistered)
		{
			RegisterQuerySuggestionProviders();
			providersRegistered = true;
		}
		if (base.SearchApplication == null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3678424u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "QuerySuggestionsJobDefinition: Search application with ID='{0}' wasn't found.", applicationId);
			return;
		}
		if (base.SearchApplication.Status != SPObjectStatus.Online)
		{
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsQuerySuggestionsTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "QuerySuggestionsDictionaries", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), "Search application status is not online.");
			return;
		}
		if (base.SearchApplication.IsPaused() != 0)
		{
			if (base.SearchApplication.IsPaused() != 2)
			{
				Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsQuerySuggestionsTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "QuerySuggestionsDictionaries", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), "Search application status is paused.");
				return;
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3678425u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "{0}: Search application is in backup/restore state.", JobName);
		}
		Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsQuerySuggestionsTimerJobStarted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId);
		try
		{
			using SystemClient systemClient = base.SearchApplication.GetSystemClient();
			CtsConnection val = new CtsConnection(systemClient);
			try
			{
				foreach (Microsoft.Office.Server.Search.Administration.IQuerySuggestionProvider provider in providers)
				{
					provider.Execute(val);
				}
				providers.Count((Microsoft.Office.Server.Search.Administration.IQuerySuggestionProvider querySuggestionProvider) => querySuggestionProvider.GetLastExecutionInfo() != null && querySuggestionProvider.GetLastExecutionInfo().State == EvaluationState.Completed);
			}
			finally
			{
				((IDisposable)val)?.Dispose();
			}
		}
		catch (Exception ex)
		{
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsQuerySuggestionsTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "QuerySuggestionsDictionaries", Microsoft.Office.Server.Diagnostics.ULS.CorrelationGetVisibleID(), ex.ToString());
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_Format_FlowFailed), new object[2]
			{
				"QuerySuggestionsDictionaries",
				Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID()
			}));
		}
		Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsQuerySuggestionsTimerJobCompleted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId);
	}

	public static void EnsureJob(SearchServiceApplication application)
	{
		Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.EnsureSearchTimerJob(application, JobName, () => new Microsoft.Office.Server.Search.Administration.QuerySuggestionsJobDefinition(application));
	}
}
