using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.SharePoint.Diagnostics.Denali.ExtendedEvents;

namespace Microsoft.SharePoint.Diagnostics;

internal sealed class SPDenaliXEventQueryCollector : SPXEventQueryCollector
{
	public SPDenaliXEventQueryCollector(string sessionName, string connString, Version sqlServerVersion)
		: base(sessionName, connString, sqlServerVersion)
	{
		RegisterEvents();
	}

	protected override void RegisterEvents()
	{
		List<SqlExtendedEvent> list = new List<SqlExtendedEvent>();
		list.Add(new Microsoft.SharePoint.Diagnostics.Denali.ExtendedEvents.ModuleEnd());
		list.Add(new Microsoft.SharePoint.Diagnostics.Denali.ExtendedEvents.SqlStatementCompleted());
		list.Add(new Microsoft.SharePoint.Diagnostics.Denali.ExtendedEvents.RpcCompleted());
		list.Add(new SqlBatchCompleted());
		List<SqlExtendedEvent> list2 = list;
		Guid empty = Guid.Empty;
		Guid guid = new Guid("FFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFF");
		string predicate = string.Format(CultureInfo.InvariantCulture, "Where package0.Greater_than_equal_unicode_string(sqlserver.client_app_name,'SharePoint Diagnostics:{0}') \r\n                    AND package0.Less_than_equal_unicode_string(sqlserver.client_app_name,'SharePoint Diagnostics:{1}')", new object[2] { empty, guid });
		foreach (SqlExtendedEvent item in list2)
		{
			item.Predicate = predicate;
			item.RegisteredActions.Add(XEventActions.sqlserver_client_app_name);
			item.RegisteredActions.Add(XEventActions.sqlserver_plan_handle);
			item.RegisteredActions.Add(XEventActions.sqlserver_sql_text);
			item.RegisteredActions.Add(XEventActions.sqlserver_session_id);
		}
		XEventsSession[] sessions = m_Sessions;
		foreach (XEventsSession xEventsSession in sessions)
		{
			xEventsSession.RegisterEvent(list2);
			xEventsSession.RegisterListener<Microsoft.SharePoint.Diagnostics.Denali.ExtendedEvents.SqlStatementCompleted>(OnSqlStatementCompleted);
			xEventsSession.RegisterListener<Microsoft.SharePoint.Diagnostics.Denali.ExtendedEvents.RpcCompleted>(OnRpcCompleted);
			xEventsSession.RegisterListener<Microsoft.SharePoint.Diagnostics.Denali.ExtendedEvents.ModuleEnd>(OnModuleEnd);
			xEventsSession.RegisterListener<SqlBatchCompleted>(OnSqlBatchCompleted);
		}
	}

	private void OnRpcCompleted(Microsoft.SharePoint.Diagnostics.Denali.ExtendedEvents.RpcCompleted evt)
	{
		ULS.SendTraceTag(1079258u, ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Medium, "Get RpcComplete Event: Timestamp {0}, attache Id {1}", evt.TimeStampUtc, evt.AttachId);
		if (!(evt.TimeStampUtc < m_lastBatchTimeUtc) && (!(evt.TimeStampUtc == m_lastBatchTimeUtc) || !InBoundaryList(evt)))
		{
			ConstructBoundaryList(evt);
			QueryData queryData = AppendSqlEventToQuery(evt);
			queryData.CPU = evt.CpuTime / 1000;
			queryData.PhysicalWrites = evt.Writes;
			queryData.Text = evt.Statement;
			queryData.Duration = (long)evt.Duration / 1000L;
			if (evt.ObjectName.Equals("sp_executesql", StringComparison.OrdinalIgnoreCase))
			{
				queryData.Procedure = "RawSqlText";
			}
			else
			{
				queryData.Procedure = evt.ObjectName;
			}
			ExtractInfoFromEvent(evt, out var correlationId, out var scopeId);
			queryData.CorrelationId = correlationId;
			queryData.ScopeId = scopeId;
			FinishProcessingQuery(evt.AttachId);
		}
	}

	private void OnModuleEnd(Microsoft.SharePoint.Diagnostics.Denali.ExtendedEvents.ModuleEnd evt)
	{
		if (!(evt.TimeStampUtc < m_lastBatchTimeUtc) && (!(evt.TimeStampUtc == m_lastBatchTimeUtc) || !InBoundaryList(evt)))
		{
			ConstructBoundaryList(evt);
			QueryData query = AppendSqlEventToQuery(evt);
			SPXEventQueryCollector.AppendExecutionPlan(query, evt);
		}
	}

	private void OnSqlStatementCompleted(Microsoft.SharePoint.Diagnostics.Denali.ExtendedEvents.SqlStatementCompleted evt)
	{
		ULS.SendTraceTag(1079259u, ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Medium, "Get OnSqlStatementCompleted Event: Timestamp {0}, attache Id {1}", evt.TimeStampUtc, evt.AttachId);
		if (!(evt.TimeStampUtc < m_lastBatchTimeUtc) && (!(evt.TimeStampUtc == m_lastBatchTimeUtc) || !InBoundaryList(evt)))
		{
			ConstructBoundaryList(evt);
			string text = evt.GetAction(XEventActions.sqlserver_sql_text) as string;
			if (!(text == "SET STATISTICS IO ON"))
			{
				QueryData query = AppendSqlEventToQuery(evt);
				SPXEventQueryCollector.AppendExecutionPlan(query, evt);
			}
		}
	}

	private void OnSqlBatchCompleted(SqlBatchCompleted evt)
	{
		ULS.SendTraceTag(1857119u, ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Medium, "Get OnSqlBatchCompleted Event: Timestamp {0}, attache Id {1}", evt.TimeStampUtc, evt.AttachId);
		if (evt.TimeStampUtc < m_lastBatchTimeUtc || (evt.TimeStampUtc == m_lastBatchTimeUtc && InBoundaryList(evt)))
		{
			return;
		}
		ConstructBoundaryList(evt);
		string text = evt.GetAction(XEventActions.sqlserver_sql_text) as string;
		if (!(text == "SET STATISTICS IO ON"))
		{
			QueryData queryData = AppendSqlEventToQuery(evt);
			queryData.CPU += evt.CpuTime / 1000;
			queryData.PhysicalWrites += evt.Writes;
			queryData.Text += evt.BatchText;
			queryData.Duration = (long)evt.Duration / 1000L;
			queryData.Procedure = "RawSqlText";
			if (queryData.CorrelationId == Guid.Empty || queryData.ScopeId == 0)
			{
				ExtractInfoFromEvent(evt, out var correlationId, out var scopeId);
				queryData.CorrelationId = correlationId;
				queryData.ScopeId = scopeId;
			}
			FinishProcessingQuery(evt.AttachId);
		}
	}
}
