using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Search.Query;

[ClientCallableType(Name = "SearchExecutor", ServerTypeId = "{8D2AC302-DB2F-46FE-9015-872B35F15098}", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SearchExecutor
{
	private const int MaxAsyncQueries = 5;

	private bool? originalRequestorHasRemoteAPIsPermission;

	private bool OriginalRequestorHasRemoteAPIsPermission
	{
		get
		{
			if (!originalRequestorHasRemoteAPIsPermission.HasValue)
			{
				throw new SPException("Attempted to retrieve OriginalRequestorHasRemoteAPIsPermission from outside of RunWithRemoteAPIsPermission block.");
			}
			return originalRequestorHasRemoteAPIsPermission.Value;
		}
	}

	[ClientCallableMethod(RequiredRight = ResourceRight.None)]
	public SearchExecutor()
	{
	}

	public ResultTableCollection ExecuteQuery(Query query)
	{
		ResultTableCollection resultTableCollection = ExecuteQueryInternal(query);
		query.DoPostQueryResultProcessing(resultTableCollection);
		return resultTableCollection;
	}

	internal Task<ResultTableCollection> ExecuteQueryAsync(Query query)
	{
		WindowsIdentity windowsIdentity = WindowsIdentity.GetCurrent();
		Guid correlationId = Guid.NewGuid();
		ULS.SendTraceTag(7082971u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchExecutor::ExecuteQueryAsync - Starting async query with correlationID: {0}", correlationId.ToString());
		return Task.Factory.StartNew(delegate
		{
			ResultTableCollection resultTableCollection = ExecuteQueryTask(query, correlationId, windowsIdentity);
			query.DoPostQueryResultProcessing(resultTableCollection);
			return resultTableCollection;
		});
	}

	private ResultTableCollection ExecuteQueryInternal(Query query)
	{
		using (new SPMonitoredScope("SearchExecutor.ExecuteQuery"))
		{
			if (query == null)
			{
				throw new ArgumentNullException("query");
			}
			if (query.Id == null)
			{
				query.Id = Guid.NewGuid().ToString();
			}
			return query.ExecuteQuery();
		}
	}

	[ClientCallableMethod(ScriptReturnJsonObject = true, Name = "ExecuteQuery", RequiredRight = ResourceRight.None)]
	public ResultTableCollection ExecuteQuery_Client(Query query)
	{
		using (new SPMonitoredScope("SearchExecutor.ExecuteQuery_Client"))
		{
			return RunWithRemoteAPIsPermission(delegate
			{
				if (query == null)
				{
					throw new ArgumentNullException("query");
				}
				return ExecuteQuery(query);
			});
		}
	}

	public Dictionary<string, ResultTableCollection> ExecuteQueries(Dictionary<string, Query> queries, bool handleExceptions = false)
	{
		using (new SPMonitoredScope("SearchExecutor.ExecuteQueries"))
		{
			LogIdentity("SearchExecutor.ExecuteQueries");
			Dictionary<string, ResultTableCollection> dictionary = new Dictionary<string, ResultTableCollection>();
			if (queries.Count == 1)
			{
				KeyValuePair<string, Query> keyValuePair = queries.FirstOrDefault();
				dictionary.Add(keyValuePair.Key, ExecuteQuery(keyValuePair.Value));
				return dictionary;
			}
			WindowsIdentity windowsIdentity = WindowsIdentity.GetCurrent();
			List<string> list = queries.Keys.ToList();
			int num = 0;
			while (num < list.Count)
			{
				Dictionary<string, Task<ResultTableCollection>> dictionary2 = new Dictionary<string, Task<ResultTableCollection>>();
				int num2 = ((num + 5 <= list.Count) ? (num + 5) : list.Count);
				for (int i = num; i < num2; i++)
				{
					string key = list[i];
					Query state = queries[key];
					Guid correlationId = Guid.NewGuid();
					ULS.SendTraceTag(2233794u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchExecutor::ExecuteQueries - Starting ExecuteQueryTask with correlation id {0}", correlationId.ToString());
					Task<ResultTableCollection> value = Task<ResultTableCollection>.Factory.StartNew((object obj) => ExecuteQueryTask((Query)obj, correlationId, windowsIdentity), state);
					dictionary2.Add(key, value);
				}
				try
				{
					Task.WaitAll(dictionary2.Values.ToArray());
					RetrieveQueryResults(dictionary2, dictionary);
				}
				catch (AggregateException ex)
				{
					if (!handleExceptions)
					{
						throw ex.InnerExceptions.FirstOrDefault();
					}
					RetrieveQueryResults(dictionary2, dictionary);
				}
				num = num2;
			}
			ProcessResults(queries, dictionary);
			return dictionary;
		}
	}

	private void ProcessResults(Dictionary<string, Query> queries, Dictionary<string, ResultTableCollection> results)
	{
		foreach (string key in queries.Keys)
		{
			Query query = queries[key];
			ResultTableCollection results2 = null;
			if (results.ContainsKey(key))
			{
				results2 = results[key];
			}
			query.DoPostQueryResultProcessing(results2);
		}
	}

	private T RunWithRemoteAPIsPermission<T>(Func<T> f)
	{
		originalRequestorHasRemoteAPIsPermission = SPContext.Current.Web.DoesUserHavePermissions(SPBasePermissions.UseRemoteAPIs);
		T result;
		using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.UseRemoteAPIs))
		{
			result = f();
		}
		originalRequestorHasRemoteAPIsPermission = null;
		return result;
	}

	private void RetrieveQueryResults(Dictionary<string, Task<ResultTableCollection>> queryTasks, Dictionary<string, ResultTableCollection> results)
	{
		foreach (KeyValuePair<string, Task<ResultTableCollection>> queryTask in queryTasks)
		{
			Task<ResultTableCollection> value = queryTask.Value;
			if (value.Status != TaskStatus.Faulted)
			{
				results.Add(queryTask.Key, value.Result);
				continue;
			}
			Query query = (Query)value.AsyncState;
			string queryId = ((query != null) ? query.Id : string.Empty);
			ResultTableCollection resultTableCollection = new ResultTableCollection();
			resultTableCollection.QueryTerms = new string[1] { (query != null) ? query.QueryText : string.Empty };
			resultTableCollection.QueryId = queryId;
			ResultTableCollection value2 = resultTableCollection;
			results.Add(queryTask.Key, value2);
		}
	}

	[ClientCallableMethod(ScriptReturnJsonObject = true, Name = "ExecuteQueries", RequiredRight = ResourceRight.None)]
	public Dictionary<string, ResultTableCollection> ExecuteQueries_Client(string[] queryIds, Query[] queries, bool handleExceptions)
	{
		using (new SPMonitoredScope("SearchExecutor.ExecuteQueries_Client"))
		{
			return RunWithRemoteAPIsPermission(delegate
			{
				if (queryIds == null)
				{
					throw new ArgumentNullException("queryIds");
				}
				if (queries == null)
				{
					throw new ArgumentNullException("queries");
				}
				if (queryIds.Length != queries.Length)
				{
					throw new ArgumentException("queryIds");
				}
				Dictionary<string, Query> dictionary = new Dictionary<string, Query>();
				int i = 0;
				for (int num = queryIds.Length; i < num; i++)
				{
					if (queryIds[i] == null)
					{
						throw new ArgumentException("queryIds");
					}
					try
					{
						dictionary.Add(queryIds[i], queries[i]);
					}
					catch (ArgumentException)
					{
						throw new ArgumentException("queryIds");
					}
				}
				return ExecuteQueries(dictionary, handleExceptions);
			});
		}
	}

	private ResultTableCollection ExecuteQueryTask(Query query, Guid correlationId, WindowsIdentity windowsIdentity)
	{
		WindowsImpersonationContext windowsImpersonationContext = null;
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		Guid guid = ULS.CorrelationGet();
		ULS.CorrelationStart(correlationId);
		ULS.SendTraceTag(6157898u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchExecutor::ExecuteQueryTask - Starting query task for parent correlation id {0}", guid.ToString());
		try
		{
			if (!Thread.CurrentPrincipal.Identity.IsAuthenticated)
			{
				if (windowsIdentity != null)
				{
					windowsImpersonationContext = windowsIdentity.Impersonate();
				}
				else
				{
					ULS.SendTraceTag(2426443u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchExecutor::ExecuteQueryTask - System.Threading.Thread.CurrentPrincipal.Identity.IsAuthenticated is false and windowsIdentity received is null. Current windows identity is {0}", (WindowsIdentity.GetCurrent() == null) ? string.Empty : WindowsIdentity.GetCurrent().Name);
				}
			}
			LogIdentity("SearchExecutor.ExecuteQueryTask");
			return ExecuteQueryInternal(query);
		}
		finally
		{
			if (windowsImpersonationContext != null)
			{
				windowsImpersonationContext.Undo();
				windowsImpersonationContext = null;
			}
			ULS.CorrelationEnd();
			stopwatch.Stop();
			ULS.SendTraceTag(6157899u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchExecutor::ExecuteQueryTask - Completed query task with correlation id: {0}, task time: {1} ms", correlationId.ToString(), stopwatch.ElapsedMilliseconds);
		}
	}

	private static void LogIdentity(string location)
	{
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.VerboseEx))
		{
			ULS.SendTraceTag(2426444u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.VerboseEx, "In {0}, CurrentPrincipal = {1}, WindowsIdentity.GetCurrent = {2}, ExecutionContext.IsFlowSuppressed() = {3}, SecurityContext.IsFlowSuppressed() = {4}, SecurityContext.IsWindowsIdentityFlowSuppressed() = {5}", location, Thread.CurrentPrincipal.Identity.Name, WindowsIdentity.GetCurrent().Name, ExecutionContext.IsFlowSuppressed(), System.Security.SecurityContext.IsFlowSuppressed(), System.Security.SecurityContext.IsWindowsIdentityFlowSuppressed());
		}
	}
}
