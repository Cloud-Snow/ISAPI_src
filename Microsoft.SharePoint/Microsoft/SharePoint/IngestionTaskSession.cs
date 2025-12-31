using System;
using System.Collections.Generic;
using System.Threading;
using Microsoft.WindowsAzure.Storage;
using Microsoft.WindowsAzure.Storage.Auth;
using Microsoft.WindowsAzure.Storage.Table;
using Microsoft.WindowsAzure.Storage.Table.Protocol;

namespace Microsoft.SharePoint;

internal class IngestionTaskSession
{
	private const int OperationBatchSize = 100;

	private const int QueryBatchSize = 1000;

	private const string AzureTableNamePrefix = "IngestionTask";

	private readonly CloudStorageAccount storageAccount;

	private string tenantId;

	private string jobId;

	private CloudTable table;

	private object lockObj = new object();

	private static readonly int CreateAttemptMax = 100;

	private static readonly int CreateAttemptWait = 5000;

	private CloudTable Table
	{
		get
		{
			if (table == null)
			{
				lock (lockObj)
				{
					if (table == null)
					{
						table = GetTable();
					}
				}
			}
			return table;
		}
	}

	internal IngestionTaskSession(string tenantId, string connectionString)
	{
		if (string.IsNullOrEmpty(tenantId))
		{
			throw new ArgumentNullException("tenantId");
		}
		this.tenantId = tenantId;
		storageAccount = ((string.IsNullOrEmpty(connectionString) || "UseDevelopmentStorage=true".Equals(connectionString, StringComparison.OrdinalIgnoreCase)) ? CloudStorageAccount.DevelopmentStorageAccount : CloudStorageAccount.Parse(connectionString));
	}

	internal IngestionTaskSession(string tenantId, string storageAccountName, string accessKey)
	{
		//IL_0054: Unknown result type (might be due to invalid IL or missing references)
		//IL_005f: Expected O, but got Unknown
		//IL_005a: Unknown result type (might be due to invalid IL or missing references)
		//IL_0064: Expected O, but got Unknown
		if (string.IsNullOrEmpty(tenantId))
		{
			throw new ArgumentNullException("tenantId");
		}
		if (string.IsNullOrEmpty(storageAccountName))
		{
			throw new ArgumentNullException("storageAccountName");
		}
		if (string.IsNullOrEmpty(accessKey))
		{
			throw new ArgumentNullException("accessKey");
		}
		this.tenantId = tenantId;
		storageAccount = new CloudStorageAccount(new StorageCredentials(storageAccountName, accessKey), true);
	}

	internal IngestionTaskSession(string tenantId, string storageAccountName, string accessKey, string jobId)
	{
		//IL_0070: Unknown result type (might be due to invalid IL or missing references)
		//IL_007b: Expected O, but got Unknown
		//IL_0076: Unknown result type (might be due to invalid IL or missing references)
		//IL_0080: Expected O, but got Unknown
		if (string.IsNullOrEmpty(tenantId))
		{
			throw new NullReferenceException("tenantId");
		}
		if (string.IsNullOrEmpty(storageAccountName))
		{
			throw new NullReferenceException("storageAccountName");
		}
		if (string.IsNullOrEmpty(accessKey))
		{
			throw new NullReferenceException("accessKey");
		}
		if (string.IsNullOrEmpty(jobId))
		{
			throw new NullReferenceException("jobId");
		}
		this.tenantId = tenantId;
		this.jobId = jobId;
		storageAccount = new CloudStorageAccount(new StorageCredentials(storageAccountName, accessKey), true);
	}

	internal void Save(IngestionTask ingestionTask)
	{
		if (ingestionTask == null)
		{
			throw new ArgumentNullException("ingestionTask");
		}
		FixBeforeUpdate(ingestionTask);
		TableOperation val = TableOperation.InsertOrMerge((ITableEntity)(object)ingestionTask);
		Table.Execute(val, (TableRequestOptions)null, (OperationContext)null);
	}

	internal void Save(IEnumerable<IngestionTask> ingestionTasks)
	{
		TaskBatchOperation(ingestionTasks);
	}

	private void TaskBatchOperation(IEnumerable<IngestionTask> ingestionTasks, bool isDelete = false)
	{
		//IL_0023: Unknown result type (might be due to invalid IL or missing references)
		//IL_0029: Expected O, but got Unknown
		//IL_0072: Unknown result type (might be due to invalid IL or missing references)
		//IL_0078: Expected O, but got Unknown
		if (ingestionTasks == null)
		{
			throw new ArgumentNullException("ingestionTasks");
		}
		lock (lockObj)
		{
			int num = 0;
			TableBatchOperation val = new TableBatchOperation();
			foreach (IngestionTask ingestionTask2 in ingestionTasks)
			{
				IngestionTask ingestionTask = ingestionTask2;
				if (ingestionTask != null)
				{
					if (isDelete)
					{
						val.Delete((ITableEntity)(object)ingestionTask);
					}
					else
					{
						FixBeforeUpdate(ingestionTask);
						val.InsertOrMerge((ITableEntity)(object)ingestionTask);
					}
					num++;
					if (num == 100)
					{
						Table.ExecuteBatch(val, (TableRequestOptions)null, (OperationContext)null);
						val = new TableBatchOperation();
						num = 0;
					}
				}
			}
			if (num != 0)
			{
				Table.ExecuteBatch(val, (TableRequestOptions)null, (OperationContext)null);
			}
		}
	}

	internal void Delete(string jobId, string taskId)
	{
		if (jobId == null)
		{
			throw new ArgumentNullException("jobId");
		}
		if (taskId == null)
		{
			throw new ArgumentNullException("taskId");
		}
		IngestionTask ingestionTask = Read(jobId, taskId);
		if (ingestionTask == null)
		{
			throw new ArgumentException("task");
		}
		TableOperation val = TableOperation.Delete((ITableEntity)(object)ingestionTask);
		Table.Execute(val, (TableRequestOptions)null, (OperationContext)null);
	}

	internal void Delete(IEnumerable<IngestionTask> ingestionTasks)
	{
		TaskBatchOperation(ingestionTasks, isDelete: true);
	}

	internal void DeleteAll()
	{
		Delete(FindAll());
	}

	internal IngestionTask Read(string jobId, string taskId)
	{
		if (string.IsNullOrEmpty(jobId))
		{
			throw new ArgumentNullException("jobId");
		}
		if (string.IsNullOrEmpty(taskId))
		{
			throw new ArgumentNullException("taskId");
		}
		TableOperation val = TableOperation.Retrieve<IngestionTask>(jobId, taskId);
		TableResult val2 = Table.Execute(val, (TableRequestOptions)null, (OperationContext)null);
		return val2.Result as IngestionTask;
	}

	internal IEnumerable<IngestionTask> Find(IngestionTaskQueryFilter queryFilter, int numberOfTasks, string sortKey)
	{
		if (queryFilter == null)
		{
			throw new ArgumentNullException("queryFilter");
		}
		if (numberOfTasks < 0)
		{
			throw new ArgumentException("numberOfTasks");
		}
		string queryString = GetQueryString(queryFilter);
		TableQuery<IngestionTask> val = ((numberOfTasks != int.MaxValue) ? new TableQuery<IngestionTask>().Where(queryString).Take((int?)numberOfTasks) : new TableQuery<IngestionTask>().Where(queryString));
		return Table.ExecuteQuery<IngestionTask>(val, (TableRequestOptions)null, (OperationContext)null);
	}

	internal IEnumerable<IngestionTask> FindAll()
	{
		string queryString = GetQueryString(new IngestionTaskQueryFilter
		{
			JobId = jobId
		});
		TableQuery<IngestionTask> val = new TableQuery<IngestionTask>().Where(queryString);
		return Table.ExecuteQuery<IngestionTask>(val, (TableRequestOptions)null, (OperationContext)null);
	}

	internal long TaskIterator(IngestionTaskQueryFilter queryFilter, Action<IngestionTask> action, int invokeTaskBatchSize = 10, int maxTaskInvokedPerSession = 1000)
	{
		long num = 0L;
		bool flag = true;
		while (num < maxTaskInvokedPerSession && flag)
		{
			flag = false;
			IEnumerable<IngestionTask> enumerable = Find(queryFilter, invokeTaskBatchSize, string.Empty);
			foreach (IngestionTask item in enumerable)
			{
				flag = true;
				action(item);
				num++;
			}
			if (invokeTaskBatchSize == int.MaxValue)
			{
				flag = false;
			}
		}
		return num;
	}

	private string GetQueryString(IngestionTaskQueryFilter queryFilter)
	{
		string empty = string.Empty;
		if (queryFilter.JobId != null)
		{
			empty = AndQueryString(empty, TableQuery.GenerateFilterCondition(IngestionTask.IngestionTaskSchema.JobId, "eq", queryFilter.JobId));
		}
		else
		{
			if (string.IsNullOrEmpty(jobId))
			{
				throw new ArgumentNullException("jobId", "JobId is required to filter query to one job");
			}
			empty = AndQueryString(empty, TableQuery.GenerateFilterCondition(IngestionTask.IngestionTaskSchema.JobId, "eq", jobId));
		}
		if (queryFilter.TaskId != null)
		{
			empty = AndQueryString(empty, TableQuery.GenerateFilterCondition(IngestionTask.IngestionTaskSchema.TaskId, "eq", queryFilter.TaskId));
		}
		if (queryFilter.Status != null && queryFilter.Status.Length > 0)
		{
			string text = string.Empty;
			IngestionTaskStatus[] status = queryFilter.Status;
			foreach (IngestionTaskStatus ingestionTaskStatus in status)
			{
				text = OrQueryString(text, TableQuery.GenerateFilterConditionForInt(IngestionTask.IngestionTaskSchema.StatusInternal, "eq", (int)ingestionTaskStatus));
			}
			if (!string.IsNullOrEmpty(text))
			{
				empty = AndQueryString(empty, text);
			}
		}
		if (queryFilter.Priority.HasValue)
		{
			empty = AndQueryString(empty, TableQuery.GenerateFilterConditionForInt(IngestionTask.IngestionTaskSchema.Priority, "eq", queryFilter.Priority.Value));
		}
		if (queryFilter.TargetId != null)
		{
			empty = AndQueryString(empty, TableQuery.GenerateFilterCondition(IngestionTask.IngestionTaskSchema.TargetId, "eq", queryFilter.TargetId));
		}
		if (queryFilter.MinCreatedTime.HasValue)
		{
			empty = AndQueryString(empty, TableQuery.GenerateFilterConditionForDate(IngestionTask.IngestionTaskSchema.CreatedTime, "ge", (DateTimeOffset)queryFilter.MinCreatedTime.Value));
		}
		if (queryFilter.MaxCreatedTime.HasValue)
		{
			empty = AndQueryString(empty, TableQuery.GenerateFilterConditionForDate(IngestionTask.IngestionTaskSchema.CreatedTime, "le", (DateTimeOffset)queryFilter.MaxCreatedTime.Value));
		}
		if (queryFilter.MinLastModifiedTime.HasValue)
		{
			empty = AndQueryString(empty, TableQuery.GenerateFilterConditionForDate(IngestionTask.IngestionTaskSchema.LastModifiedTime, "ge", (DateTimeOffset)queryFilter.MinLastModifiedTime.Value));
		}
		if (queryFilter.MaxLastModifiedTime.HasValue)
		{
			empty = AndQueryString(empty, TableQuery.GenerateFilterConditionForDate(IngestionTask.IngestionTaskSchema.LastModifiedTime, "le", (DateTimeOffset)queryFilter.MaxLastModifiedTime.Value));
		}
		if (queryFilter.WorkloadJobId != null)
		{
			empty = AndQueryString(empty, TableQuery.GenerateFilterCondition(IngestionTask.IngestionTaskSchema.WorkloadJobId, "eq", queryFilter.WorkloadJobId));
		}
		if (queryFilter.BlobName != null)
		{
			empty = AndQueryString(empty, TableQuery.GenerateFilterCondition(IngestionTask.IngestionTaskSchema.BlobName, "eq", queryFilter.BlobName));
		}
		if (queryFilter.BlobUri != null)
		{
			empty = AndQueryString(empty, TableQuery.GenerateFilterCondition(IngestionTask.IngestionTaskSchema.BlobUri, "eq", queryFilter.BlobUri));
		}
		if (queryFilter.SkippedItemCount.HasValue)
		{
			empty = AndQueryString(empty, TableQuery.GenerateFilterConditionForInt(IngestionTask.IngestionTaskSchema.SkippedItemCount, "eq", queryFilter.SkippedItemCount.Value));
		}
		if (queryFilter.ErrorCode.HasValue)
		{
			empty = AndQueryString(empty, TableQuery.GenerateFilterConditionForInt(IngestionTask.IngestionTaskSchema.ErrorCodeInternal, "eq", (int)queryFilter.ErrorCode.Value));
		}
		if (queryFilter.MinScheduledTime.HasValue)
		{
			empty = AndQueryString(empty, TableQuery.GenerateFilterConditionForDate(IngestionTask.IngestionTaskSchema.MinScheduledTime, "le", (DateTimeOffset)queryFilter.MinScheduledTime.Value));
		}
		return empty;
	}

	private string AndQueryString(string queryString, string queryToAnd)
	{
		if (string.IsNullOrEmpty(queryString))
		{
			return queryToAnd;
		}
		return TableQuery.CombineFilters(queryString, "and", queryToAnd);
	}

	private string OrQueryString(string queryString, string queryToOr)
	{
		if (string.IsNullOrEmpty(queryString))
		{
			return queryToOr;
		}
		return TableQuery.CombineFilters(queryString, "or", queryToOr);
	}

	private void FixBeforeUpdate(IngestionTask task)
	{
		if (task.CreatedTime == DateTime.MinValue)
		{
			task.CreatedTime = DateTime.UtcNow;
		}
		if (task.QueuedTime == DateTime.MinValue)
		{
			DateTimeOffset minDateTime = TableConstants.MinDateTime;
			task.QueuedTime = minDateTime.DateTime;
		}
		if (task.CompletedTime == DateTime.MinValue)
		{
			DateTimeOffset minDateTime2 = TableConstants.MinDateTime;
			task.CompletedTime = minDateTime2.DateTime;
		}
		if (task.MinScheduledTime == DateTime.MinValue)
		{
			DateTimeOffset minDateTime3 = TableConstants.MinDateTime;
			task.MinScheduledTime = minDateTime3.DateTime;
		}
		task.LastModifiedTime = DateTime.UtcNow;
	}

	private CloudTable GetTable()
	{
		//IL_0022: Expected O, but got Unknown
		CloudTable tableReference = GetTableReference();
		int num = 0;
		while (num < CreateAttemptMax && !tableReference.Exists((TableRequestOptions)null, (OperationContext)null))
		{
			num++;
			try
			{
				if (tableReference.CreateIfNotExists((TableRequestOptions)null, (OperationContext)null))
				{
					num = CreateAttemptMax;
				}
			}
			catch (StorageException ex)
			{
				StorageException ex2 = ex;
				if (num >= CreateAttemptMax)
				{
					throw ex2;
				}
				Thread.Sleep(CreateAttemptWait);
			}
		}
		return tableReference;
	}

	private CloudTable GetTableReference()
	{
		CloudTableClient val = storageAccount.CreateCloudTableClient();
		return val.GetTableReference(GetTableName());
	}

	private string GetTableName()
	{
		string text = tenantId.Replace("-", "0").Replace("@", "0").Replace(".", "0");
		return "IngestionTask" + text;
	}
}
