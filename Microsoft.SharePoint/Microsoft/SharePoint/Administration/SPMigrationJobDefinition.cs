using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Runtime.Serialization.Formatters.Binary;
using System.Threading;
using AbsBlobStore;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal class SPMigrationJobDefinition : SPWorkItemJobDefinition
{
	internal const string DefaultName = "job-migration";

	internal const uint DefaultCheckpointUpdateIntervalInSec = 60u;

	internal const string smp_maxConnection = "smp_maxConnection";

	internal const string smp_debugQueue = "smp_debugQueue";

	internal const string smp_debugQueueOff = "smp_debugQueueOff";

	internal const string smp_maxJob = "smp_maxJob";

	internal const string smp_sqlVsDirectAzureResourceUtializationRatio = "smp_sqlVsDa";

	internal const string smp_multiThreading = "smp_multiThreading";

	private const int MaxDirectAzureJobDefault = 8;

	private const int MaxDirectAzureJobLimit = 64;

	private const int SqlVsDaResourceRatioDefault = 8;

	private const int MaxAliveSeconds = 3600;

	internal static readonly Guid MigrationWorkItemType = new Guid("AC6B3990-9840-479C-983F-F6FDC3969D5B");

	internal static string CheckpointUpdateIntervalProperty = "checkpointupdateinterval";

	internal static DeploymentRealtimeLogger FarmRealTimeDebugLogger = new DeploymentRealtimeLogger();

	private static readonly Dictionary<Guid, SPMigrationJobThread> _jobList = new Dictionary<Guid, SPMigrationJobThread>();

	private static readonly object _syncRoot = new object();

	public override string DisplayName => SPResource.GetString("SPMigrationJobDefinationTimerJobTitle");

	public override string Description => SPResource.GetString("SPMigrationJobDefinationTimerJobDescription");

	public override bool AutoDeleteWorkItemWhenException => false;

	public override bool EnableBackup => true;

	public SPMigrationJobDefinition()
	{
	}

	public SPMigrationJobDefinition(string name, SPWebApplication webApplication)
		: base(name, webApplication, SPJobLockType.ContentDatabase)
	{
	}

	public override Guid WorkItemType()
	{
		return MigrationWorkItemType;
	}

	private string EnsureDebugQueue()
	{
		try
		{
			string text = (string)base.Properties["smp_debugQueue"];
			if (base.Properties.Contains("smp_debugQueueOff") && base.Properties["smp_debugQueueOff"].ToString().Equals("yes", StringComparison.InvariantCultureIgnoreCase))
			{
				return null;
			}
			if (string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(8741185u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: Start getting azure props from store");
				AbsBlobStoreInfo currentContentAbsStore = AbsHostServices.GetCurrentContentAbsStore();
				ABSHostConfig hostRuntimeConfig = currentContentAbsStore.GetHostRuntimeConfig(ULS.CorrelationGetVisibleID());
				if (hostRuntimeConfig != null && hostRuntimeConfig.SMPDebugQueue != null)
				{
					text = hostRuntimeConfig.SMPDebugQueue;
					base.Properties["smp_debugQueue"] = text;
					Update();
				}
				ULS.SendTraceTag(8741186u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: Finished getting azure props from store, {0}", text);
			}
			return text;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8741187u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: Unexpected exception getting debug queue, {0}", ex.Message);
			return null;
		}
	}

	protected override bool ProcessWorkItem(SPContentDatabase contentDatabase, SPWorkItemCollection workItems, SPWorkItem workItem, SPJobState jobState)
	{
		string debugUri = EnsureDebugQueue();
		FarmRealTimeDebugLogger.RealtimeLogger = new SPRealtimeLog(null, debugUri);
		FarmRealTimeDebugLogger.ReportBotStateToDebugQueue(_jobList);
		if (_jobList != null)
		{
			ULS.SendTraceTag(8180184u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: there are currently {0} multi-threaded jobs in the pool: {1}", _jobList.Count, string.Join(",", _jobList.Keys));
		}
		bool? flag = null;
		if (_jobList != null && _jobList.ContainsKey(workItem.Id) && _jobList[workItem.Id].ThreadObject != null)
		{
			flag = _jobList[workItem.Id].ThreadObject.IsAlive;
			if (flag == true)
			{
				workItem.DeliveryDate += new TimeSpan(0, 20, 0);
				workItem.Update();
				ULS.SendTraceTag(8180185u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: workitem {0} is already started and running within managed thread {1}. Will recheck job status at {2}", workItem.Id, _jobList[workItem.Id].ThreadObject.ManagedThreadId, workItem.DeliveryDate);
				return true;
			}
		}
		if (GetUpdateIntervalProperty() > 3600)
		{
			throw new SPException("Migration Job: GetUpdateIntervalProperty is too long");
		}
		SPMigrationWorkItemPayload payload = GetPayload(workItem);
		if (!flag.HasValue && payload.lastProcessingHeartBeat.HasValue && payload.lastProcessingHeartBeat.GetValueOrDefault().AddSeconds(3600.0) > DateTime.UtcNow)
		{
			workItem.DeliveryDate += new TimeSpan(0, 0, 3600);
			workItem.Update();
			FarmRealTimeDebugLogger.ReportWorkItemState(workItem, "Postpone deliverytime with MaxAliveSeconds as it's already started in another machine.");
			ULS.SendTraceTag(7882006u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: {0} lastProcessingHeartBeat is {1}, set DeliveryDate to {2}", workItem.Id, payload.lastProcessingHeartBeat, workItem.DeliveryDate);
		}
		else
		{
			if (payload.lastProcessingHeartBeat.HasValue)
			{
				ULS.SendTraceTag(7882007u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.High, "Migration job: {0} lastProcessingHeartBeat {1} has expired. Will restart the job", workItem.Id, payload.lastProcessingHeartBeat);
			}
			if (flag == false)
			{
				ULS.SendTraceTag(8943826u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.High, "Migration job: {0} thread {1} still exists in current machine but its IsLive is false. Will restart the job", workItem.Id, _jobList[workItem.Id].ThreadObject.ManagedThreadId);
			}
			List<Guid> list = new List<Guid>();
			foreach (KeyValuePair<Guid, SPMigrationJobThread> job in _jobList)
			{
				SPMigrationJobThread value = job.Value;
				if (value.ThreadObject != null && !value.ThreadObject.IsAlive)
				{
					list.Add(job.Key);
				}
			}
			foreach (Guid item in list)
			{
				ULS.SendTraceTag(7675992u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: Thread for job {0} completed or needs to be restarted. Remove it from pool", item);
				_jobList.Remove(item);
			}
			GetMultiThreadingProperties(out var useMultiThreading, out var sqlVsDaRatio, out var maxDirectAzureJobs, out var maxConnection);
			try
			{
				ServicePoint servicePoint = ServicePointManager.FindServicePoint(new Uri(payload.azureContainerSourceUri));
				lock (_syncRoot)
				{
					servicePoint.ConnectionLimit = maxConnection;
				}
				ULS.SendTraceTag(7882004u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: smp_maxConnection set to {0} for Uri: {1}", maxConnection, payload.azureContainerSourceUri);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7882005u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: smp_maxConnection error. Exception: {0}", ex.Message);
			}
			if (CanStartNewJob(maxDirectAzureJobs, sqlVsDaRatio, contentDatabase))
			{
				debugUri = null;
				if (base.Properties.Contains("smp_debugQueue"))
				{
					debugUri = (string)base.Properties["smp_debugQueue"];
				}
				Guid guid = Guid.NewGuid();
				SPMigrationJobThread sPMigrationJobThread = new SPMigrationJobThread(contentDatabase, workItems, workItem, jobState, GetUpdateIntervalProperty(), debugUri, guid);
				UpdatePayloadHeartbeat(workItem);
				if (!useMultiThreading)
				{
					ULS.SendTraceTag(7882008u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: in single thread mode, starting synchronous job for {0}", workItem.Id);
					sPMigrationJobThread.ProcessWorkItemThread();
				}
				else
				{
					Thread thread = (sPMigrationJobThread.ThreadObject = new Thread(sPMigrationJobThread.ProcessWorkItemThread));
					_jobList[workItem.Id] = sPMigrationJobThread;
					thread.Name = "MigrationJob:" + workItem.Id;
					ULS.SendTraceTag(7675993u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: Starting managed thread {0} for job {1}, DirectAzure is {2}, new correlation id {3}, with total of {4} thread active", thread.ManagedThreadId, workItem.Id, contentDatabase.EnableDirectWriteToAbs, guid, _jobList.Count);
					thread.Start();
				}
			}
			else
			{
				workItem.DeliveryDate += new TimeSpan(0, 1, 0);
				workItem.Update();
				FarmRealTimeDebugLogger.ReportWorkItemState(workItem, "Postpone deliverydate after 1 minute as current machine thread pool is full");
				ULS.SendTraceTag(8180186u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: skip starting a new thread because the pool is full. Will recheck the thread pool availability at {0}", workItem.DeliveryDate);
			}
		}
		return true;
	}

	internal static SPMigrationWorkItemPayload GetPayload(SPWorkItem workItem)
	{
		SPMigrationWorkItemPayload sPMigrationWorkItemPayload;
		try
		{
			using MemoryStream serializationStream = new MemoryStream(workItem.BinaryPayload);
			sPMigrationWorkItemPayload = new BinaryFormatter().Deserialize(serializationStream) as SPMigrationWorkItemPayload;
		}
		catch (Exception ex)
		{
			throw new SPException("Migration Job: unexpected exception with workItem.BinaryPayload Deserialize, " + ex.Message);
		}
		if (sPMigrationWorkItemPayload == null)
		{
			throw new SPException("Migration Job: payLoad cannot be null");
		}
		return sPMigrationWorkItemPayload;
	}

	internal static void SavePayload(SPWorkItem workItem, SPMigrationWorkItemPayload payLoad)
	{
		using (MemoryStream memoryStream = new MemoryStream())
		{
			new BinaryFormatter().Serialize(memoryStream, payLoad);
			workItem.BinaryPayload = memoryStream.ToArray();
		}
		workItem.Update();
	}

	internal static void UpdatePayloadHeartbeat(SPWorkItem workItem)
	{
		SPMigrationWorkItemPayload payload = GetPayload(workItem);
		payload.lastProcessingHeartBeat = DateTime.UtcNow;
		SavePayload(workItem, payload);
		ULS.SendTraceTag(8180187u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Set the initial lastProcessingHeartBeat to {0}", payload.lastProcessingHeartBeat);
	}

	internal static void UpdateWorkItemOnAbort(SPWorkItem workItem, string message)
	{
		SPMigrationWorkItemPayload payload = GetPayload(workItem);
		payload.lastProcessingHeartBeat = DateTime.UtcNow.AddSeconds(-3600.0);
		workItem.DeliveryDate += new TimeSpan(0, 10, 0);
		SavePayload(workItem, payload);
		FarmRealTimeDebugLogger.ReportWorkItemState(workItem, "Updated workitem deliverydate and heartbeat due to job abort on error " + message);
		ULS.SendTraceTag(8943827u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Updated workitem on abort - set last heartbeat as expired as {0}; postpone deliverydate 10 more minutes to {1}.", payload.lastProcessingHeartBeat, workItem.DeliveryDate);
	}

	private uint GetUpdateIntervalProperty()
	{
		uint result = 60u;
		if (base.Properties.ContainsKey(CheckpointUpdateIntervalProperty))
		{
			if (uint.TryParse(Convert.ToString(base.Properties[CheckpointUpdateIntervalProperty]), out result))
			{
				ULS.SendTraceTag(7675994u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Set the migration checkpoint update interval to {0} seconds.", result);
			}
			else
			{
				ULS.SendTraceTag(7675995u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.High, "Could not parse the specified checkpoint update interval value in seconds. The specified value is {0}. The expected value is 0 to {1}. Use the default update interval {2} seconds instead.", base.Properties[CheckpointUpdateIntervalProperty], uint.MaxValue, 60u);
				result = 60u;
			}
		}
		return result;
	}

	private T GetTimerJobProperty<T>(string propertyName, T defaultValue)
	{
		T result = defaultValue;
		if (base.Properties.Contains(propertyName))
		{
			try
			{
				result = (T)Convert.ChangeType(base.Properties[propertyName], typeof(T));
			}
			catch (Exception ex)
			{
				result = defaultValue;
				ULS.SendTraceTag(7675991u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: Using default value {0} for property {1}, due to exception: {2}", defaultValue, propertyName, ex.Message);
			}
		}
		return result;
	}

	private void GetMultiThreadingProperties(out bool useMultiThreading, out int sqlVsDaRatio, out int maxDirectAzureJobs, out int maxConnection)
	{
		useMultiThreading = GetTimerJobProperty("smp_multiThreading", defaultValue: true);
		sqlVsDaRatio = GetTimerJobProperty("smp_sqlVsDa", 8);
		if (sqlVsDaRatio <= 0)
		{
			sqlVsDaRatio = 8;
		}
		maxDirectAzureJobs = GetTimerJobProperty("smp_maxJob", 8);
		if (maxDirectAzureJobs <= 0 || maxDirectAzureJobs > 64)
		{
			maxDirectAzureJobs = 8;
		}
		maxConnection = GetTimerJobProperty("smp_maxConnection", maxDirectAzureJobs);
		if (maxConnection <= 1 || maxConnection > maxDirectAzureJobs)
		{
			maxConnection = maxDirectAzureJobs;
		}
		ULS.SendTraceTag(7675990u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: set the following multi-threading values based on timer job properties: Use multi-threading {0}; Max job threads {1}; Sql vs DA ratio {2}; Max connections {3}", useMultiThreading, maxDirectAzureJobs, sqlVsDaRatio, maxConnection);
	}

	private bool CanStartNewJob(int maxJobWeight, int sqlVsDaRatio, SPContentDatabase db)
	{
		int num = _jobList.Count((KeyValuePair<Guid, SPMigrationJobThread> kvp) => kvp.Value.IsDirectAzure);
		int num2 = num + (_jobList.Count - num) * sqlVsDaRatio + (db.EnableDirectWriteToAbs ? 1 : sqlVsDaRatio);
		ULS.SendTraceTag(8180188u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: there're {0} existing DirectAzure jobs, {1} non-DirectAzure jobs. DirectAzure mode for current db {2}. The calculated total job weight is: {3}, max job weight is: {4}. Starting a new job: {5}", num, _jobList.Count() - num, db.EnableDirectWriteToAbs, num2, maxJobWeight, num2 <= maxJobWeight);
		return num2 <= maxJobWeight;
	}
}
