using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.Threading;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Diagnostics;

internal sealed class SPDiagnosticsXEventQueryDataProvider : SPDiagnosticsProvider
{
	private static Dictionary<string, SPXEventQueryCollector> s_DatabaseCollectors = new Dictionary<string, SPXEventQueryCollector>();

	private static bool s_IsRunning = false;

	[Persisted]
	private SPDiagnosticDataStore m_DataStore = new SPUsageDBScopeStore();

	[Persisted]
	private int m_EventDumpInterval = 5000;

	internal static DateTime LastJobExecuteOUtcTime { get; set; }

	public int EventDumpInterval
	{
		get
		{
			return m_EventDumpInterval;
		}
		set
		{
			m_EventDumpInterval = value;
		}
	}

	public override string TableName => string.Empty;

	public override IList<SPColumnDefinition> Columns => new List<SPColumnDefinition>();

	public SPDiagnosticDataStore DataStore => m_DataStore;

	public SPDiagnosticsXEventQueryDataProvider()
	{
	}

	public SPDiagnosticsXEventQueryDataProvider(SPService service)
		: base(SPResource.GetString(Thread.CurrentThread.CurrentUICulture, "DatabasePerfMetricProviderJobName"), "job-diagnostics-sql-performance-metric-provider", "every 1 minutes", service, SPJobLockType.Job)
	{
	}

	protected override void Ensure()
	{
	}

	public override void Sync()
	{
		SPDiagnosticsMetricsProvider local = SPDiagnosticsMetricsProvider.Local;
		LastJobExecuteOUtcTime = DateTime.UtcNow;
		string valueOrDefault = SPFarm.Local.InitializationSettings.GetValueOrDefault("Deployment_TargetEnvironment", string.Empty);
		if (!s_IsRunning && DataStore.IsReady && !local.IsDisabled && local.LastRunTime != DateTime.MinValue && valueOrDefault == string.Empty)
		{
			ThreadPool.QueueUserWorkItem(delegate
			{
				s_IsRunning = true;
				DoWork();
			});
		}
	}

	private void DoWork()
	{
		ULS.SendTraceTag(296002u, ULSCat.msoulscat_WSS_Health, ULSTraceLevel.Medium, "Start Sql Query data XEvent collector");
		lock (s_DatabaseCollectors)
		{
			while (!base.IsDisabled)
			{
				try
				{
					if (!JobHasTransferred())
					{
						using (new SPMonitoredScope("XEvent Processing", 5000u, new SPSqlQueryCounter(1000)))
						{
							InspectDatabaseServers();
						}
					}
					Thread.Sleep(m_EventDumpInterval);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(582802u, ULSCat.msoulscat_WSS_Health, ULSTraceLevel.Unexpected, "XEvent collector experiences error {0} ", ex.Message);
				}
			}
			s_IsRunning = false;
			foreach (KeyValuePair<string, SPXEventQueryCollector> s_DatabaseCollector in s_DatabaseCollectors)
			{
				try
				{
					s_DatabaseCollector.Value.Stop();
				}
				catch (Exception ex2)
				{
					ULS.SendExceptionTag(296003u, ULSCat.msoulscat_WSS_Health, ex2, "Failed to Sql Query data XEvent collector on {0} ", s_DatabaseCollector.Key);
				}
			}
			s_DatabaseCollectors.Clear();
		}
	}

	private bool JobHasTransferred()
	{
		if (base.Schedule is SPMinuteSchedule)
		{
			SPMinuteSchedule sPMinuteSchedule = base.Schedule as SPMinuteSchedule;
			return LastJobExecuteOUtcTime.AddMinutes(2 * sPMinuteSchedule.Interval) < DateTime.UtcNow;
		}
		return true;
	}

	private void InspectDatabaseServers()
	{
		foreach (SPDatabaseServiceInstance instance in base.Farm.Services.GetValue<SPDatabaseService>().Instances)
		{
			if (!ShouldMonitor(instance))
			{
				continue;
			}
			SPXEventQueryCollector value = null;
			try
			{
				if (!s_DatabaseCollectors.TryGetValue(instance.NormalizedDataSource, out value))
				{
					value = CreateAndStartCollector(instance);
					s_DatabaseCollectors.Add(instance.NormalizedDataSource, value);
				}
				value.ProcessData();
				foreach (SPXEventQueryCollector.QueryData query in value.Queries)
				{
					if (query != null)
					{
						DataStore.Add(query.BuildSPDiagnosticsData());
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(296004u, ULSCat.msoulscat_WSS_Health, ULSTraceLevel.Medium, "Failed to Sql Query data XEvent collector on {0}. The error is {1}", instance.NormalizedDataSource, ex.Message);
			}
			finally
			{
				value?.Clear();
			}
		}
	}

	private bool ShouldMonitor(SPDatabaseServiceInstance dbInstance)
	{
		bool flag = false;
		foreach (SPDatabase database in dbInstance.Databases)
		{
			if (database.SqlSession.IsSqlAzure)
			{
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			return dbInstance.Databases.Count > 0;
		}
		return false;
	}

	private SPXEventQueryCollector CreateAndStartCollector(SPDatabaseServiceInstance dbInstance)
	{
		SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder();
		sqlConnectionStringBuilder.DataSource = dbInstance.NormalizedDataSource;
		sqlConnectionStringBuilder.InitialCatalog = "Master";
		sqlConnectionStringBuilder.IntegratedSecurity = true;
		ClearLegacySessions(sqlConnectionStringBuilder.ConnectionString);
		string sessionName = string.Format(CultureInfo.InvariantCulture, "SharePoint_Diagnostics_{0}", new object[1] { base.Farm.Id.ToString("N") });
		SPXEventQueryCollector sPXEventQueryCollector = SPXEventQueryCollector.CreateQueryCollector(sessionName, sqlConnectionStringBuilder.ConnectionString);
		try
		{
			sPXEventQueryCollector.Start();
		}
		catch (SqlException ex)
		{
			sPXEventQueryCollector = null;
			ULS.SendTraceTag(296005u, ULSCat.msoulscat_WSS_Health, ULSTraceLevel.Unexpected, "Failed to Sql Query data XEvent collector on {0} with error {1}", dbInstance.NormalizedDataSource, ex.Message);
		}
		return sPXEventQueryCollector;
	}

	private void ClearLegacySessions(string connString)
	{
		SqlSession sqlSession = new SqlSession(connString);
		List<string> list = new List<string>();
		using (SqlCommand command = new SqlCommand("SELECT name FROM sys.server_event_sessions WHERE name LIKE 'SharePoint_Diagnostics%' and startup_state=0"))
		{
			try
			{
				using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(command);
				while (sqlDataReader.Read())
				{
					list.Add(sqlDataReader.GetString(0));
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(582803u, ULSCat.msoulscat_WSS_Health, ULSTraceLevel.Unexpected, "Cannot get legacy event sessions {0}", ex.Message);
			}
		}
		foreach (string item in list)
		{
			string cmdText = string.Format(CultureInfo.InvariantCulture, "DROP EVENT SESSION {0} ON SERVER", new object[1] { item });
			using SqlCommand command2 = new SqlCommand(cmdText);
			try
			{
				sqlSession.ExecuteNonQuery(command2);
			}
			catch (SqlException ex2)
			{
				ULS.SendTraceTag(582804u, ULSCat.msoulscat_WSS_Health, ULSTraceLevel.Unexpected, "Cannot drop legacy event sessions {0} because error {1}", item, ex2.Message);
			}
		}
	}
}
