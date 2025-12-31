using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Health;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Administration.Health;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class CrawlStoresMayBeFragmented : SPRepairableHealthAnalysisRule
{
	private enum HealthStatus
	{
		Good,
		Bad,
		Failed
	}

	public override string Summary => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchHealthRule_Summary_CrawlStoresMayBeFragmented);

	public override string Explanation => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchHealthRule_Explanation_CrawlStoresMayBeFragmented);

	public override string Remedy => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchHealthRule_Remedy_PropertyStoresAreFragmented);

	public override SPHealthCheckErrorLevel ErrorLevel => SPHealthCheckErrorLevel.Warning;

	public override SPHealthCategory Category => SPHealthCategory.Performance;

	public override long KnowledgeBaseArticleId => 169679L;

	public override SPHealthAnalysisRuleAutomaticExecutionParameters AutomaticExecutionParameters
	{
		get
		{
			SPHealthAnalysisRuleAutomaticExecutionParameters sPHealthAnalysisRuleAutomaticExecutionParameters = new SPHealthAnalysisRuleAutomaticExecutionParameters();
			sPHealthAnalysisRuleAutomaticExecutionParameters.Schedule = SPHealthCheckSchedule.Daily;
			sPHealthAnalysisRuleAutomaticExecutionParameters.Scope = SPHealthCheckScope.Any;
			sPHealthAnalysisRuleAutomaticExecutionParameters.ServiceType = typeof(SPTimerService);
			sPHealthAnalysisRuleAutomaticExecutionParameters.RepairAutomatically = true;
			return sPHealthAnalysisRuleAutomaticExecutionParameters;
		}
	}

	private HealthStatus ProcessRule()
	{
		ULS.SendTraceTag(1731295600u, ULSCat.msoulscat_SEARCH_HealthRule_Events, ULSTraceLevel.Verbose, "Process health rule: CrawlStoresMayBeFragmented.");
		HealthStatus result = HealthStatus.Bad;
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			ULS.SendTraceTag(1731295601u, ULSCat.msoulscat_SEARCH_HealthRule_Events, ULSTraceLevel.High, "Can't get farm. Skipping the rule.");
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoFarm));
		}
		SearchService service = SearchService.GetService(local);
		if (service == null)
		{
			ULS.SendTraceTag(1731295602u, ULSCat.msoulscat_SEARCH_HealthRule_Events, ULSTraceLevel.High, "Can't get search service. Skipping the rule.");
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchService));
		}
		if (SPManager.Instance.Mode != Mode.None)
		{
			ULS.SendTraceTag(1731295603u, ULSCat.msoulscat_SEARCH_HealthRule_Events, ULSTraceLevel.High, "Farm is in upgrade state. Skipping the rule.");
			throw new InvalidOperationException();
		}
		SearchServiceApplication searchServiceApplication = null;
		List<IAsyncResult> list = new List<IAsyncResult>();
		int maxdopLevel = 0;
		float defragThreshold = 10f;
		foreach (SPServiceApplication searchApplication in service.SearchApplications)
		{
			searchServiceApplication = searchApplication as SearchServiceApplication;
			if (!(searchServiceApplication != null))
			{
				continue;
			}
			if (searchServiceApplication.RestoreIsRunning || searchServiceApplication.BackupIsRunning)
			{
				ULS.SendTraceTag(1731295604u, ULSCat.msoulscat_SEARCH_HealthRule_Events, ULSTraceLevel.High, "SearchServiceApplication '{0}' is in restore/backup state. Skipping the rule.", searchServiceApplication.Name);
				result = HealthStatus.Failed;
				continue;
			}
			int num = (int)(searchServiceApplication.TryGetProperty("FlightSyncCrawlStoreDefrag") ?? ((object)1));
			bool flag = num != 0;
			maxdopLevel = (int)(searchServiceApplication.TryGetProperty("CrawlStoreDefragMaxdop") ?? ((object)1));
			num = (int)(searchServiceApplication.TryGetProperty("CrawlStoreDefragThreshold") ?? ((object)10));
			defragThreshold = num;
			foreach (CrawlStore item2 in (IEnumerable<CrawlStore>)searchServiceApplication.CrawlStores)
			{
				ULS.SendTraceTag(1731295605u, ULSCat.msoulscat_SEARCH_HealthRule_Events, ULSTraceLevel.Verbose, "Scanning SearchServiceApplication: '{0}', CrawlStore: '{1}', for index fragmentation.", searchServiceApplication.Name, item2.Name);
				try
				{
					Microsoft.Office.Server.Search.Administration.AsyncSqlSession sqlSession = new Microsoft.Office.Server.Search.Administration.AsyncSqlSession(item2.Database.SqlSession);
					if (DatabaseIsBeingUpgraded(sqlSession))
					{
						ULS.SendTraceTag(1731295606u, ULSCat.msoulscat_SEARCH_HealthRule_Events, ULSTraceLevel.High, "Database '{0}' is being upgraded. Skipping the rule.", item2.Database.Name);
						result = HealthStatus.Failed;
						continue;
					}
					IAsyncResult item = StartAsyncDefrag(sqlSession, ProcessOffline: false, maxdopLevel, defragThreshold);
					if (flag)
					{
						List<IAsyncResult> list2 = new List<IAsyncResult>();
						list2.Add(item);
						ProcessResultsAndRetryIfNeeded(list2, maxdopLevel, defragThreshold);
					}
					else
					{
						list.Add(item);
					}
				}
				catch (SqlException ex)
				{
					Microsoft.Office.Server.Search.Administration.AsyncSqlSession.WaitAllAsyncResults(list);
					ULS.SendExceptionTag(1731295607u, ULSCat.msoulscat_SEARCH_HealthRule_Events, ex, "An error occured while running database maintenance rules.");
				}
			}
		}
		ProcessResultsAndRetryIfNeeded(list, maxdopLevel, defragThreshold);
		return result;
	}

	private static void ProcessResultsAndRetryIfNeeded(List<IAsyncResult> AsyncResults, int maxdopLevel, float defragThreshold)
	{
		List<IAsyncResult> list = ProcessResults(AsyncResults, OfflineMode: false, maxdopLevel, defragThreshold);
		if (list != null && list.Count > 0)
		{
			List<IAsyncResult> list2 = ProcessResults(list, OfflineMode: true, maxdopLevel, defragThreshold);
			if (list2 != null && list2.Count > 0)
			{
				Microsoft.Office.Server.Search.Administration.AsyncSqlSession.WaitAllAsyncResults(list2);
			}
		}
	}

	private static List<IAsyncResult> ProcessResults(List<IAsyncResult> AsyncResults, bool OfflineMode, int maxdopLevel, float defragThreshold)
	{
		Microsoft.Office.Server.Search.Administration.AsyncSqlSession.WaitAllAsyncResults(AsyncResults);
		List<IAsyncResult> list = new List<IAsyncResult>();
		List<Microsoft.Office.Server.Search.Administration.AsyncSqlSession> list2 = new List<Microsoft.Office.Server.Search.Administration.AsyncSqlSession>();
		foreach (IAsyncResult AsyncResult in AsyncResults)
		{
			if (!(AsyncResult is Microsoft.Office.Server.Search.Administration.AsyncReaderRequest asyncReaderRequest))
			{
				continue;
			}
			try
			{
				Microsoft.Office.Server.Search.Administration.AsyncSqlSession.EndExecuteNonQuery(asyncReaderRequest);
			}
			catch (SqlException ex)
			{
				if (ex.Number == 1712 && !OfflineMode)
				{
					if (asyncReaderRequest.AsyncState is Microsoft.Office.Server.Search.Administration.AsyncSqlSession item)
					{
						list2.Add(item);
					}
					continue;
				}
				ULS.SendExceptionTag(1731295608u, ULSCat.msoulscat_SEARCH_HealthRule_Events, ex, "An error occured while scanning the database for index fragmentation.");
				throw;
			}
			catch (Exception ex2)
			{
				ULS.SendExceptionTag(1731295609u, ULSCat.msoulscat_SEARCH_HealthRule_Events, ex2, "An error occured while scanning the database for index fragmentation.");
				throw;
			}
		}
		foreach (Microsoft.Office.Server.Search.Administration.AsyncSqlSession item3 in list2)
		{
			ULS.SendTraceTag(1731295610u, ULSCat.msoulscat_SEARCH_HealthRule_Events, ULSTraceLevel.Verbose, "CrawlStoresMayBeFragmented - rerun defragmentation offline: {0}", item3.ConnectionString);
			IAsyncResult item2 = StartAsyncDefrag(item3, ProcessOffline: true, maxdopLevel, defragThreshold);
			list.Add(item2);
		}
		return list;
	}

	private static IAsyncResult StartAsyncDefrag(Microsoft.Office.Server.Search.Administration.AsyncSqlSession sqlSession, bool ProcessOffline, int maxdopLevel, float defragThreshold)
	{
		using SqlCommand sqlCommand = new SqlCommand("[dbo].[proc_MSS_DefragGathererIndexes]");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Bit);
		sqlCommand.Parameters["@ReturnValue"].Direction = ParameterDirection.ReturnValue;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@ProcessOffline", SqlDbType.Bit);
		sqlParameter.Value = ProcessOffline;
		SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@maxdopLevel", SqlDbType.Int);
		sqlParameter2.Value = maxdopLevel;
		SqlParameter sqlParameter3 = sqlCommand.Parameters.Add("@DefragThreshold", SqlDbType.Float);
		sqlParameter3.Value = defragThreshold;
		return sqlSession.BeginExecuteNonQuery(sqlSession, null, sqlCommand);
	}

	public override SPHealthCheckStatus Check()
	{
		return SPHealthCheckStatus.Failed;
	}

	public override SPHealthRepairStatus Repair()
	{
		HealthStatus healthStatus = ProcessRule();
		if (healthStatus == HealthStatus.Bad)
		{
			return SPHealthRepairStatus.Succeeded;
		}
		return SPHealthRepairStatus.Failed;
	}

	private bool DatabaseIsBeingUpgraded(SqlSession sqlSession)
	{
		try
		{
			using SqlCommand sqlCommand = new SqlCommand("\r\nSELECT \r\n    COUNT(*)\r\nFROM \r\n    sys.dm_tran_locks \r\nWITH (NOLOCK) \r\nWHERE\r\n   resource_database_id = DB_ID() AND\r\n   (resource_subtype = 'BULKOP_BACKUP_DB' OR\r\n   resource_subtype = 'BULKOP_BACKUP_LOG')");
			sqlCommand.CommandType = CommandType.Text;
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.Read() && sqlDataReader.GetInt32(0) > 0)
			{
				return true;
			}
		}
		catch
		{
		}
		return false;
	}
}
