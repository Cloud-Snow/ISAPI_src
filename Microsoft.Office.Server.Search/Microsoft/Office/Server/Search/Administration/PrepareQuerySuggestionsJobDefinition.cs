using System;
using System.Data;
using System.Data.SqlClient;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.RankerTuning;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("898f4530-07c7-4ae2-af16-8743fb8c09c3")]
internal sealed class PrepareQuerySuggestionsJobDefinition : SPJobDefinition
{
	private static readonly string ScheduleString = "daily between 01:00:00 and 23:30:00";

	private static readonly string LogPrefix = "Prepare query suggestions job: ";

	private static readonly string PrepareQuerySuggestionsJobDefinitionName = Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.PrepareQuerySuggestionsJobDefinition_Title);

	public override string DisplayName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.PrepareQuerySuggestionsJobDefinition_Title);

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.PrepareQuerySuggestionsJobDefinition_Description);

	public PrepareQuerySuggestionsJobDefinition()
	{
	}

	internal PrepareQuerySuggestionsJobDefinition(SearchService service)
		: base(PrepareQuerySuggestionsJobDefinitionName, service, null, SPJobLockType.Job)
	{
		base.Schedule = SPSchedule.FromString(ScheduleString);
	}

	public override void Provision()
	{
		ULS.SendTraceTag(1684682874u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Provision PrepareQuerySuggestionsJob: Begin ({0}).", base.IsDisabled ? "Disabled" : "Enabled");
		if (base.IsDisabled)
		{
			base.IsDisabled = false;
			Update();
		}
		ULS.SendTraceTag(1684683056u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Provision PrepareQuerySuggestionsJob: End.");
	}

	public override void Unprovision()
	{
		if (!base.IsDisabled)
		{
			base.IsDisabled = true;
			Update();
		}
	}

	public override void Execute(Guid targetInstanceId)
	{
		ULS.SendTraceTag(1684683057u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "Beginning execution.");
		if (base.Status != SPObjectStatus.Online || base.Service.Status != SPObjectStatus.Online)
		{
			return;
		}
		try
		{
			Microsoft.Office.Server.Search.Administration.PrepareQueriesForQuerySuggestions prepareQueriesForQuerySuggestions = new Microsoft.Office.Server.Search.Administration.PrepareQueriesForQuerySuggestions();
			foreach (SearchServiceApplication searchApplication in SearchService.Service.SearchApplications)
			{
				try
				{
					if (searchApplication == null)
					{
						continue;
					}
					if (searchApplication.Status != SPObjectStatus.Online || searchApplication.SearchAdminDatabase.Status != SPObjectStatus.Online)
					{
						ULS.SendTraceTag(1684683058u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "Skipping aplication '{0}' because it is offline", searchApplication.Name);
						continue;
					}
					if (Microsoft.Office.Server.Search.Administration.PrepareQueriesForQuerySuggestions.PreProcessQueries(searchApplication))
					{
						prepareQueriesForQuerySuggestions.PrepareLocalQueries(searchApplication);
						prepareQueriesForQuerySuggestions.PostProcessQueries(searchApplication);
						prepareQueriesForQuerySuggestions.UpdatePopularQueryBloomFilters(searchApplication);
					}
					else
					{
						ULS.SendTraceTag(1955846u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "Skipping query suggestion processing for application '{0}' because it is disabled", searchApplication.Name);
					}
					DoTuningToolCleanup(searchApplication);
				}
				catch (SqlException ex)
				{
					ULS.SendTraceTag(1684683059u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, LogPrefix + "Error preparing query suggestions for application {0} : {1}", searchApplication.Name, ex.ToString());
				}
			}
			foreach (SearchServiceApplication searchApplication2 in SearchService.Service.SearchApplications)
			{
				try
				{
					Microsoft.Office.Server.Search.Administration.ResultBlockRankingModelUpdate resultBlockRankingModelUpdate = new Microsoft.Office.Server.Search.Administration.ResultBlockRankingModelUpdate();
					resultBlockRankingModelUpdate.Execute(searchApplication2);
				}
				catch (SqlException ex2)
				{
					ULS.SendTraceTag(1394527u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, LogPrefix + "Error updating block ranking models from query logs in PrepreQueries timer job {0} : {1}", searchApplication2.Name, ex2.ToString());
				}
			}
		}
		catch (SqlException ex3)
		{
			ULS.SendTraceTag(1684683060u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, LogPrefix + "Error preparing query suggesions. {0}", ex3.ToString());
		}
		ULS.SendTraceTag(1684683061u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "Executed successfully.");
	}

	internal void DoTuningToolCleanup(SearchServiceApplication searchApp)
	{
		ULS.SendTraceTag(1394595u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TuningToolCleanupJobDefinition started for SearchApplication '{0}'.", searchApp.DisplayName);
		int cleanupJobPeriodicityInDays = Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.CleanupJobPeriodicityInDays;
		try
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_TuningToolCleanup");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@CleanupInterval", SqlDbType.Int).Value = cleanupJobPeriodicityInDays;
			searchApp.SearchSettingsStoreSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendExceptionTag(1394624u, ULSCat.msoulscat_SEARCH_Admin, ex, "TuningToolCleanupTimerJob failed with SqlException {0}.", ex.Message);
		}
		ULS.SendTraceTag(1394625u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TuningToolCleanupTimerJob finished for SearchApplication '{0}'.", searchApp.DisplayName);
	}

	internal static void EnsureInstantiated(SearchService service)
	{
		Microsoft.Office.Server.Search.Administration.PrepareQuerySuggestionsJobDefinition value = service.JobDefinitions.GetValue<Microsoft.Office.Server.Search.Administration.PrepareQuerySuggestionsJobDefinition>(PrepareQuerySuggestionsJobDefinitionName);
		if (null == value)
		{
			ULS.SendTraceTag(1684683062u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, LogPrefix + "Creating new job.");
			value = new Microsoft.Office.Server.Search.Administration.PrepareQuerySuggestionsJobDefinition(service);
			value.Update(ensure: true);
		}
	}
}
