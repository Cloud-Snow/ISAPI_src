using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("81a0d9e6-4c81-40d4-9cd3-b77aea1752a4")]
internal sealed class QueryLogJobDefinition : SPJobDefinition
{
	private static readonly string ScheduleString = "every 15 minutes between 0 and 59";

	private static readonly string LogPrefix = "Query logging job: ";

	private static readonly string QueryLogJobDefinitionName = Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.QueryLogJobDefinition_Title);

	public override string DisplayName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QueryLogJobDefinition_Title);

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QueryLogJobDefinition_Description);

	public QueryLogJobDefinition()
	{
	}

	internal QueryLogJobDefinition(SearchService service)
		: base(QueryLogJobDefinitionName, service, null, SPJobLockType.Job)
	{
		base.Schedule = SPSchedule.FromString(ScheduleString);
	}

	public override void Provision()
	{
		ULS.SendTraceTag(1684694583u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Provision QueryLogJob: Begin ({0}).", base.IsDisabled ? "Disabled" : "Enabled");
		if (base.IsDisabled)
		{
			base.IsDisabled = false;
			Update();
		}
		ULS.SendTraceTag(1684694584u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Provision QueryLogJob: End.");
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
		ULS.SendTraceTag(1684694585u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "Beginning execution.");
		if (base.Status != SPObjectStatus.Online || base.Service.Status != SPObjectStatus.Online)
		{
			return;
		}
		try
		{
			foreach (SearchServiceApplication searchApplication in SearchService.Service.SearchApplications)
			{
				try
				{
					if (searchApplication == null)
					{
						continue;
					}
					if (searchApplication.RestoreIsRunning)
					{
						ULS.SendTraceTag(2451591u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, LogPrefix + "Skipping application '{0}', because application restore is in progress.", searchApplication.Name);
						continue;
					}
					QueryLogSettings queryLogSettings = new QueryLogSettings(searchApplication);
					if (searchApplication.SearchAdminDatabase == null)
					{
						ULS.SendTraceTag(1684694832u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "Admin DB is null in application '{0}'", searchApplication.Name);
						continue;
					}
					if (searchApplication.Status != SPObjectStatus.Online || searchApplication.SearchAdminDatabase.Status != SPObjectStatus.Online)
					{
						ULS.SendTraceTag(1684694833u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "Skipping application '{0}' because application status is '{1}' and search administration database status is '{2}'", searchApplication.Name, searchApplication.Status.ToString(), searchApplication.SearchAdminDatabase.Status.ToString());
						continue;
					}
					if (!searchApplication.QueryLoggingEnabled)
					{
						ULS.SendTraceTag(1684694834u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "Skipping application '{0}' because query logging disabled", searchApplication.Name);
						continue;
					}
					bool flag = false;
					DateTime dateTime = searchApplication.LastQLogCleanupTime.AddDays(1.0);
					if (dateTime < DateTime.UtcNow)
					{
						flag = true;
						searchApplication.LastQLogCleanupTime = DateTime.UtcNow;
						searchApplication.Update();
						ULS.SendTraceTag(897411u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, LogPrefix + "QLog clean up scheduled for '{0}'", searchApplication.Name);
					}
					if (flag)
					{
						foreach (LinksStore item in (IEnumerable<LinksStore>)searchApplication.LinksStores)
						{
							SqlSession sqlSession = item.Database.SqlSession;
							using SqlCommand sqlCommand = new SqlCommand("proc_MSS_QLog_Cleanup");
							sqlCommand.CommandType = CommandType.StoredProcedure;
							sqlCommand.Parameters.Add("@Days", SqlDbType.Int).Value = queryLogSettings.CleanupDays;
							sqlCommand.CommandTimeout = 86400;
							sqlSession.ExecuteNonQuery(sqlCommand);
						}
					}
					Microsoft.Office.Server.Search.Query.QueryLogProcessor queryLogProcessor = new Microsoft.Office.Server.Search.Query.QueryLogProcessor(searchApplication);
					queryLogProcessor.ProcessRawQueryLogs();
					DateTime lastPatchBasePageImpressionsTime = searchApplication.LastPatchBasePageImpressionsTime;
					DateTime utcNow = DateTime.UtcNow;
					if (!(lastPatchBasePageImpressionsTime.AddDays(1.0) < utcNow))
					{
						continue;
					}
					DateTime dateTime2 = ((lastPatchBasePageImpressionsTime < utcNow.AddDays(-queryLogSettings.CleanupDays)) ? utcNow.AddDays(-queryLogSettings.CleanupDays) : lastPatchBasePageImpressionsTime.AddHours(-1.0));
					ULS.SendTraceTag(2487872u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, LogPrefix + "Starting patching base page impressions from {0} for '{1}'", dateTime2, searchApplication.Name);
					foreach (LinksStore item2 in (IEnumerable<LinksStore>)searchApplication.LinksStores)
					{
						SqlSession sqlSession2 = item2.Database.SqlSession;
						using SqlCommand sqlCommand2 = new SqlCommand("proc_MSS_QLog_PatchBasePageImpressions");
						sqlCommand2.CommandType = CommandType.StoredProcedure;
						sqlCommand2.Parameters.Add("@StartTime", SqlDbType.DateTime).Value = dateTime2;
						sqlCommand2.CommandTimeout = 86400;
						sqlSession2.ExecuteNonQuery(sqlCommand2);
					}
					searchApplication.LastPatchBasePageImpressionsTime = utcNow;
					searchApplication.Update();
				}
				catch (SqlException ex)
				{
					ULS.SendTraceTag(1684694835u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, LogPrefix + "Error inserting query info for application {0} : {1}", searchApplication.Name, ex.ToString());
					throw;
				}
				catch (InvalidOperationException ex2)
				{
					ULS.SendTraceTag(1337433u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, LogPrefix + "Error inserting query info for application {0} : {1}", searchApplication.Name, ex2.ToString());
					throw;
				}
			}
		}
		catch (SqlException ex3)
		{
			ULS.SendTraceTag(1684694836u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, LogPrefix + "Error preparing query suggesions. {0}", ex3.ToString());
			throw;
		}
		ULS.SendTraceTag(1684694837u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "Executed successfully.");
	}

	internal static Microsoft.Office.Server.Search.Administration.QueryLogJobDefinition GetInstance(SPFarm farm)
	{
		if (null == farm)
		{
			return null;
		}
		Microsoft.Office.Server.Search.Administration.QueryLogJobDefinition result = null;
		SPService value = SPFarm.Local.Services.GetValue<OfficeServerService>();
		if (null != value)
		{
			result = value.JobDefinitions.GetValue<Microsoft.Office.Server.Search.Administration.QueryLogJobDefinition>(QueryLogJobDefinitionName);
		}
		return result;
	}

	internal static void EnsureInstantiated(SearchService service)
	{
		Microsoft.Office.Server.Search.Administration.QueryLogJobDefinition value = service.JobDefinitions.GetValue<Microsoft.Office.Server.Search.Administration.QueryLogJobDefinition>(QueryLogJobDefinitionName);
		if (null == value)
		{
			ULS.SendTraceTag(1684694838u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, LogPrefix + "Creating new job.");
			value = new Microsoft.Office.Server.Search.Administration.QueryLogJobDefinition(service);
			value.Update(ensure: true);
		}
	}
}
