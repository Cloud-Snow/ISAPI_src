using System;
using System.Collections.Generic;
using System.Globalization;
using System.Management;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles.Synchronization;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("E4744CF9-44C4-4b6c-B30A-AD0996B08528")]
internal class UserProfileImportJob : Microsoft.Office.Server.Administration.UserProfileApplicationJob
{
	internal class RunResult
	{
		public SynchronizationState state = SynchronizationState.Running;

		public bool queued;

		public DateTime endTime;

		public string lastFailure;

		public Exception exception;

		public RunResult(bool queued)
		{
			this.queued = queued;
		}

		internal void SetException(Exception ex)
		{
			lastFailure = ex.Message;
			exception = ex;
			state = SynchronizationState.Error;
		}
	}

	internal abstract class SyncJobStep
	{
		private IList<SyncJobStep> dependsOn = new List<SyncJobStep>();

		private SynchronizationRunStatus runStatus;

		protected int numberOfRuns;

		protected Microsoft.Office.Server.UserProfiles.UserProfileImportJob parentJob;

		private bool disabled;

		private Thread executingThread;

		private RunResult _runResult;

		private IDictionary<string, int> resources;

		public abstract SynchronizationStage Stage { get; }

		public virtual string Name => string.Empty;

		public SynchronizationState State
		{
			get
			{
				if (runStatus == null)
				{
					return SynchronizationState.Idle;
				}
				return runStatus.State;
			}
		}

		public bool Disabled => disabled;

		protected Microsoft.Office.Server.Administration.UserProfileApplication UserProfileApplication => parentJob.UserProfileApplication;

		internal bool ResourcesAllocated => resources != null;

		public SyncJobStep(Microsoft.Office.Server.UserProfiles.UserProfileImportJob parentJob, bool disabled)
		{
			this.parentJob = parentJob;
			this.disabled = disabled;
			parentJob.steps.Add(this);
		}

		public void AddDependency(SyncJobStep parent)
		{
			if (!Disabled && parent != null && !parent.Disabled && !dependsOn.Contains(parent))
			{
				dependsOn.Add(parent);
			}
		}

		public bool DependsOn(SyncJobStep other)
		{
			foreach (SyncJobStep item in dependsOn)
			{
				if (item == other || item.DependsOn(other))
				{
					return true;
				}
			}
			return false;
		}

		internal void SetRunStatus(SynchronizationRunStatus rs)
		{
			if (runStatus != null && runStatus.State == SynchronizationState.Running)
			{
				runStatus.state = 2;
				runStatus.endTime = rs.endTime;
				parentJob.statusChanged = true;
			}
			runStatus = rs;
			checked
			{
				numberOfRuns++;
			}
		}

		public void UpdateRunStatus()
		{
			int adds = runStatus.adds;
			int updates = runStatus.updates;
			int deletes = runStatus.deletes;
			int nochanges = runStatus.nochanges;
			int failures = runStatus.failures;
			RunResult runResult = ((_runResult != null) ? null : new RunResult(queued: true));
			try
			{
				UpdateRunStatus(ref adds, ref updates, ref deletes, ref nochanges, ref failures, runResult);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(647695u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Profile sync step {0} (stage {1}) failed to update its status: {2}.", Name, Stage, ex.ToString());
				if (SPUtility.FIsProcessCriticalException(ex))
				{
					throw;
				}
			}
			if (runStatus.adds != adds)
			{
				runStatus.adds = adds;
				parentJob.statusChanged = true;
			}
			if (runStatus.nochanges != nochanges)
			{
				runStatus.nochanges = nochanges;
				parentJob.statusChanged = true;
			}
			if (runStatus.updates != updates)
			{
				runStatus.updates = updates;
				parentJob.statusChanged = true;
			}
			if (runStatus.deletes != deletes)
			{
				runStatus.deletes = deletes;
				parentJob.statusChanged = true;
			}
			if (runStatus.failures != failures)
			{
				runStatus.failures = failures;
				parentJob.statusChanged = true;
			}
			if (runResult == null)
			{
				runResult = _runResult;
			}
			if (runResult == null || runResult.state == SynchronizationState.Running)
			{
				return;
			}
			switch (runResult.state)
			{
			case SynchronizationState.Idle:
				ULS.SendTraceTag(647696u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Profile sync step {0} (stage {1}) finished successfully.", Name, Stage);
				break;
			case SynchronizationState.Canceled:
				ULS.SendTraceTag(647697u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Profile sync step {0} (stage {1}) was canceled.", Name, Stage);
				break;
			case SynchronizationState.Error:
				if (runResult.queued)
				{
					ULS.SendTraceTag(647698u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Profile sync step {0} (stage {1}) failed: {2}.", Name, Stage, (runResult.exception != null) ? runResult.exception.ToString() : runResult.lastFailure);
				}
				else
				{
					ULS.SendTraceTag(647699u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Profile sync step {0} (stage {1}) failed to schedule execution: {2}.", Name, Stage, (runResult.exception != null) ? runResult.exception.ToString() : "unknown reason");
				}
				break;
			}
			if (runResult.endTime == DateTime.MinValue)
			{
				runResult.endTime = DateTime.UtcNow;
			}
			runStatus.state = (int)runResult.state;
			runStatus.endTime = runResult.endTime;
			runStatus.lastFailure = runResult.lastFailure;
			parentJob.statusChanged = true;
			PostExecute(runResult);
			_runResult = null;
		}

		public bool StepFinished()
		{
			if (runStatus == null || numberOfRuns == 0)
			{
				if (Disabled)
				{
					return DependenciesFinished();
				}
				return false;
			}
			if (!DependenciesFinished())
			{
				return false;
			}
			switch (runStatus.State)
			{
			case SynchronizationState.Idle:
				return true;
			case SynchronizationState.Running:
				return false;
			default:
				if (Disabled || !CanRetry(runStatus.State, runStatus.lastFailure))
				{
					return true;
				}
				return numberOfRuns >= parentJob.MaxStepRetryCount;
			}
		}

		public bool CanRunNow()
		{
			if (!DependenciesFinished())
			{
				return false;
			}
			if (numberOfRuns > 0 && runStatus.endTime.AddMinutes(1 << checked(numberOfRuns - 1)) > DateTime.UtcNow)
			{
				return false;
			}
			return true;
		}

		public void StartExecution()
		{
			SetRunStatus(new SynchronizationRunStatus(Stage, Name));
			lock (parentJob.syncRuns)
			{
				parentJob.syncRuns.Add(runStatus);
			}
			parentJob.statusChanged = true;
			_runResult = new RunResult(queued: false);
			try
			{
				ThreadPool.QueueUserWorkItem(delegate(object state)
				{
					SyncJobStep syncJobStep = (SyncJobStep)state;
					syncJobStep.executingThread = Thread.CurrentThread;
					try
					{
						ULS.SendTraceTag(647700u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Profile sync step {0} (stage {1}) started execution.", Name, Stage);
						_runResult.queued = true;
						_runResult.state = syncJobStep.Execute();
						if (_runResult.state == SynchronizationState.Running)
						{
							_runResult = null;
						}
					}
					catch (ThreadAbortException)
					{
						_runResult.state = SynchronizationState.Canceled;
						Thread.ResetAbort();
					}
					catch (Exception ex3)
					{
						if (SPUtility.FIsProcessCriticalException(ex3))
						{
							throw;
						}
						_runResult.SetException(ex3);
					}
					finally
					{
						syncJobStep.executingThread = null;
						parentJob.completionEvent.Set();
					}
				}, this);
			}
			catch (Exception ex)
			{
				if (SPUtility.FIsProcessCriticalException(ex))
				{
					throw;
				}
				_runResult.SetException(ex);
			}
		}

		public void CancelStep()
		{
			ULS.SendTraceTag(647701u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Profile sync canceling step {0} (stage {1}).", Name, Stage);
			try
			{
				Cancel();
			}
			catch (Exception ex)
			{
				if (SPUtility.FIsProcessCriticalException(ex))
				{
					throw;
				}
				Thread thread = Interlocked.Exchange(ref executingThread, null);
				bool flag = !(ex is NotImplementedException);
				if (thread != null)
				{
					thread.Abort();
					if (flag)
					{
						ULS.SendTraceTag(647702u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Profile sync failed canceling step {0} (stage {1}); aborting the thread instead: {2}", Name, Stage, ex.ToString());
					}
				}
				else if (flag)
				{
					ULS.SendTraceTag(647703u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Profile sync failed canceling step {0} (stage {1}): {2}", Name, Stage, ex.ToString());
				}
			}
		}

		protected abstract SynchronizationState Execute();

		protected virtual void Cancel()
		{
			throw new NotImplementedException();
		}

		protected virtual void PostExecute(RunResult runResult)
		{
		}

		protected virtual void UpdateRunStatus(ref int adds, ref int updates, ref int deletes, ref int nochanges, ref int failures, RunResult runResult)
		{
			if (runResult != null)
			{
				runResult.state = SynchronizationState.Canceled;
			}
		}

		protected virtual bool CanRetry(SynchronizationState state, string lastFailure)
		{
			return true;
		}

		public override string ToString()
		{
			return string.Format(CultureInfo.InvariantCulture, "{0}: {1}", new object[2] { Stage, Name });
		}

		internal bool AllocateResources(bool forceAllocation)
		{
			if (resources != null)
			{
				return true;
			}
			resources = new Dictionary<string, int>();
			InitResources(resources);
			foreach (string key in resources.Keys)
			{
				if (!parentJob.availableResources.ContainsKey(key))
				{
					parentJob.availableResources.Add(key, resources[key]);
				}
			}
			if (!forceAllocation)
			{
				foreach (KeyValuePair<string, int> resource in resources)
				{
					if (parentJob.availableResources.ContainsKey(resource.Key) && parentJob.availableResources[resource.Key] < resource.Value)
					{
						resources = null;
						return false;
					}
				}
			}
			checked
			{
				foreach (KeyValuePair<string, int> resource2 in resources)
				{
					if (parentJob.availableResources.ContainsKey(resource2.Key))
					{
						parentJob.availableResources[resource2.Key] -= resource2.Value;
					}
					else
					{
						parentJob.availableResources.Add(resource2.Key, 0);
					}
				}
				return true;
			}
		}

		internal void DeallocateResources()
		{
			if (resources == null)
			{
				return;
			}
			checked
			{
				foreach (KeyValuePair<string, int> resource in resources)
				{
					parentJob.availableResources[resource.Key] += resource.Value;
				}
				resources = null;
			}
		}

		protected abstract void InitResources(IDictionary<string, int> resources);

		private bool DependenciesFinished()
		{
			while (dependsOn.Count > 0)
			{
				if (!dependsOn[0].StepFinished())
				{
					if (runStatus != null && runStatus.State != SynchronizationState.Running)
					{
						runStatus = null;
					}
					numberOfRuns = 0;
					return false;
				}
				dependsOn.RemoveAt(0);
			}
			return true;
		}
	}

	internal const string FIMResourceName = "FIM";

	internal const int FIMResourceMaxValue = 8;

	internal const string MOSSResourceName = "MOSS";

	internal const int MOSSResourceMaxValue = 4;

	internal const int ADImportFIMValue = 2;

	internal const int ADExportFIMValue = 1;

	internal const int MOSSImportFIMValue = 1;

	internal const int MOSSImportMOSSValue = 1;

	internal const int MOSSExportFIMValue = 1;

	internal const int MOSSExportMOSSValue = 1;

	internal const int BDCImportFIMValue = 1;

	internal const int BDCImportMOSSValue = 1;

	internal const int PostProcessingMOSSValue = 1;

	[Persisted]
	private int maxStepRetryCount = 3;

	[Persisted]
	private int keepHistoryInterval = 90;

	[Persisted]
	internal bool runOnceAsFullSync;

	[Persisted]
	private Microsoft.Office.Server.UserProfiles.StringSet runAsFullImport = new Microsoft.Office.Server.UserProfiles.StringSet();

	[Persisted]
	private Microsoft.Office.Server.UserProfiles.StringSet runAsFullSync = new Microsoft.Office.Server.UserProfiles.StringSet();

	[Persisted]
	private List<SynchronizationRunStatus> syncRuns = new List<SynchronizationRunStatus>();

	[Persisted]
	private DateTime lastStatusUpdate;

	[Persisted]
	private bool lastRunFailed;

	private bool statusChanged;

	private List<SyncJobStep> steps;

	private IDictionary<string, int> availableResources;

	private EventWaitHandle completionEvent;

	private HashSet<string> originalRunAsFullImport;

	private HashSet<string> originalRunAsFullSync;

	private IDictionary<string, Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent> managementAgents;

	private bool managementAgentsNeedRecycling;

	public int MaxStepRetryCount
	{
		get
		{
			return maxStepRetryCount;
		}
		set
		{
			maxStepRetryCount = Math.Max(1, value);
		}
	}

	public int KeepHistoryInterval
	{
		get
		{
			return keepHistoryInterval;
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentOutOfRangeException("KeepHistoryInterval");
			}
			keepHistoryInterval = value;
		}
	}

	public HashSet<string> RunAsFullImport => runAsFullImport;

	public HashSet<string> RunAsFullSync => runAsFullSync;

	public bool IsRunning
	{
		get
		{
			if (base.JobState == null)
			{
				return IsTimerJobRunning(this);
			}
			return true;
		}
	}

	public bool IsSynchronizationRunning
	{
		get
		{
			if (base.JobState != null)
			{
				return true;
			}
			if (LastRunFailed && !base.IsDisabled)
			{
				return true;
			}
			lock (syncRuns)
			{
				bool flag = false;
				foreach (SynchronizationRunStatus syncRun in syncRuns)
				{
					if (syncRun.State == SynchronizationState.Running)
					{
						flag = true;
						break;
					}
				}
				if (!flag)
				{
					return false;
				}
				if (lastStatusUpdate > DateTime.UtcNow.AddMinutes(-1.0))
				{
					return true;
				}
				UpdateSyncStatusData();
				foreach (SynchronizationRunStatus syncRun2 in syncRuns)
				{
					if (syncRun2.State == SynchronizationState.Running)
					{
						return true;
					}
				}
			}
			return false;
		}
	}

	internal bool LastRunFailed => lastRunFailed;

	public SynchronizationStatus SynchronizationStatus
	{
		get
		{
			SynchronizationStatus synchronizationStatus = new SynchronizationStatus(syncRuns);
			if (synchronizationStatus.State == SynchronizationState.Running && lastStatusUpdate < DateTime.UtcNow.AddMinutes(-1.0) && !IsRunning)
			{
				lock (syncRuns)
				{
					UpdateSyncStatusData();
					synchronizationStatus = new SynchronizationStatus(syncRuns);
				}
			}
			return synchronizationStatus;
		}
	}

	public DateTime LastStatusUpdate => lastStatusUpdate;

	public override string JobDisplayName => StringResourceManager.GetString("UserProfileApplication_UserProfileIncrementalImportJobName");

	public override string JobDescription => StringResourceManager.GetString("UserProfileApplication_UserProfileIncrementalImportJobDescription");

	public override SPSchedule DefaultSchedule => Microsoft.Office.Server.UserProfiles.ScheduledJobHelper.GetScheduleDaily(1);

	internal static bool IsTimerJobRunning(Microsoft.Office.Server.Administration.UserProfileApplicationJob timerJob)
	{
		bool ret = false;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			SPRunningJobCollection runningJobs = timerJob.Service.RunningJobs;
			foreach (SPRunningJob item in runningJobs)
			{
				if (item.JobDefinitionId.Equals(timerJob.Id))
				{
					switch (item.Status)
					{
					case SPRunningJobStatus.Scheduled:
					case SPRunningJobStatus.Initialized:
					case SPRunningJobStatus.Retry:
					case SPRunningJobStatus.Pausing:
						ret = true;
						break;
					case SPRunningJobStatus.Succeeded:
					case SPRunningJobStatus.Failed:
					case SPRunningJobStatus.Aborted:
						break;
					}
					break;
				}
			}
		});
		return ret;
	}

	private void UpdateSyncStatusData()
	{
		if (steps != null)
		{
			throw new InvalidOperationException();
		}
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				CreateSteps();
				RunOnePass();
			});
			lastStatusUpdate = DateTime.UtcNow;
			SPContext current = SPContext.Current;
			if (current != null && current.Web != null)
			{
				Microsoft.Office.Server.UserProfiles.Helpers.RunWithAllowUnsafeUpdates(current.Web, delegate
				{
					Update();
				});
			}
			else
			{
				Update();
			}
			statusChanged = false;
		}
		catch (Exception ex)
		{
			if (SPUtility.FIsProcessCriticalException(ex))
			{
				throw;
			}
			ULS.SendTraceTag(647694u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Failed to update the run status: {0}.", ex.ToString());
		}
		finally
		{
			steps = null;
			DisposeManagementAgents();
		}
	}

	private void CreateAvailableResources()
	{
		availableResources = new Dictionary<string, int>();
		availableResources.Add("FIM", 8);
		availableResources.Add("MOSS", 4);
	}

	public UserProfileImportJob()
	{
	}

	internal UserProfileImportJob(Microsoft.Office.Server.Administration.UserProfileApplication application)
		: base(application, "ProfileImportJob")
	{
		base.IsDisabled = true;
	}

	protected override void OnDeserialization()
	{
		base.OnDeserialization();
		if (syncRuns == null)
		{
			syncRuns = new List<SynchronizationRunStatus>();
		}
		originalRunAsFullImport = new HashSet<string>(runAsFullImport);
		originalRunAsFullSync = new HashSet<string>(runAsFullSync);
	}

	public override void Execute()
	{
		try
		{
			PropertyInfo property = typeof(SPJobDefinition).GetProperty("RunNowTime", BindingFlags.Instance | BindingFlags.NonPublic);
			if (property != null)
			{
				DateTime utcNow = DateTime.UtcNow;
				DateTime dateTime = (DateTime)property.GetValue(this, null);
				if (dateTime <= utcNow && dateTime >= utcNow.AddMinutes(-2.0))
				{
					property.SetValue(this, DateTime.MinValue, null);
				}
			}
		}
		catch (Exception ex)
		{
			if (SPUtility.FIsProcessCriticalException(ex))
			{
				throw;
			}
		}
		if (base.JobState["ResumedJob"] == null)
		{
			base.JobState["ResumedJob"] = 1;
			if (!LastRunFailed)
			{
				lock (syncRuns)
				{
					syncRuns.Clear();
				}
			}
		}
		try
		{
			CreateSteps();
		}
		finally
		{
			lastRunFailed = true;
			statusChanged = true;
			SaveStatus();
		}
		try
		{
			AddStageDependency(SynchronizationStage.ActiveDirectorySync, SynchronizationStage.MossImport);
			AddStageDependency(SynchronizationStage.ActiveDirectoryResourceSync, SynchronizationStage.MossImport);
			AddStageDependency(SynchronizationStage.LdapDirectorySync, SynchronizationStage.MossImport);
			AddStageDependency(SynchronizationStage.BusinessDataCatalogSync, SynchronizationStage.MossImport);
			AddMossDependenciesIfExportEnabled(SynchronizationStage.ActiveDirectoryImport, SynchronizationStage.ActiveDirectoryExport);
			AddMossDependenciesIfExportEnabled(SynchronizationStage.LdapDirectoryImport, SynchronizationStage.LdapDirectoryExport);
			AddStageDependency(SynchronizationStage.ActiveDirectorySync, SynchronizationStage.BusinessDataCatalogImport);
			AddStageDependency(SynchronizationStage.ActiveDirectoryResourceSync, SynchronizationStage.BusinessDataCatalogImport);
			AddStageDependency(SynchronizationStage.LdapDirectorySync, SynchronizationStage.BusinessDataCatalogImport);
			AddStageDependency(SynchronizationStage.ActiveDirectoryResourceSync, SynchronizationStage.ActiveDirectorySync);
			AddStageDependency(SynchronizationStage.MossExport, SynchronizationStage.ActiveDirectorySync);
			AddStageDependency(SynchronizationStage.MossExport, SynchronizationStage.ActiveDirectoryResourceSync);
			AddStageDependency(SynchronizationStage.MossExport, SynchronizationStage.LdapDirectorySync);
			AddStageDependency(SynchronizationStage.MossExport, SynchronizationStage.BusinessDataCatalogSync);
			CreateAvailableResources();
			completionEvent = new AutoResetEvent(initialState: false);
			int count;
			int num;
			checked
			{
				for (int i = 0; i < steps.Count; i++)
				{
					SyncJobStep syncJobStep = steps[i];
					if (syncJobStep.State == SynchronizationState.Running)
					{
						syncJobStep.AllocateResources(forceAllocation: true);
						if (syncJobStep.Disabled)
						{
							syncJobStep.CancelStep();
						}
					}
					else if (syncJobStep.Disabled)
					{
						steps.RemoveAt(i);
						i--;
					}
				}
				steps.Sort(delegate(SyncJobStep x, SyncJobStep y)
				{
					if (y.DependsOn(x))
					{
						return -1;
					}
					return x.DependsOn(y) ? 1 : 0;
				});
				count = steps.Count;
				num = count;
			}
			while (true)
			{
				lastRunFailed = RunOnePass();
				if (!lastRunFailed)
				{
					statusChanged = true;
				}
				SaveStatus();
				if (steps.Count != num)
				{
					UpdateProgress(checked((count - steps.Count) * 100) / count);
					num = steps.Count;
				}
				if (!lastRunFailed)
				{
					break;
				}
				completionEvent.WaitOne(15000, exitContext: false);
				if (managementAgentsNeedRecycling)
				{
					DisposeManagementAgents();
					managementAgentsNeedRecycling = false;
				}
			}
			if (base.UserProfileApplication.SynchronizationRunStopping)
			{
				base.UserProfileApplication.RunWithConcurrencyRetries(delegate
				{
					base.UserProfileApplication.SynchronizationRunStopping = false;
					base.UserProfileApplication.Update();
				});
			}
			if (base.UserProfileApplication.ContinousSyncRunInterval > 0)
			{
				int hour = checked(DateTime.Now.Hour + 1 + base.UserProfileApplication.ContinousSyncRunInterval) % 24;
				SPSchedule newSchedule = Microsoft.Office.Server.UserProfiles.ScheduledJobHelper.GetScheduleDaily(hour);
				CodeToRunWithRetries codeToRunWithConcurrencyRetries = delegate
				{
					base.Schedule = newSchedule;
					Update();
				};
				RunWithConcurrencyRetries(codeToRunWithConcurrencyRetries);
			}
		}
		finally
		{
			DisposeManagementAgents();
		}
	}

	internal Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent GetManagementAgent(string name)
	{
		while (true)
		{
			IDictionary<string, Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent> dictionary = managementAgents;
			if (dictionary != null)
			{
				if (!dictionary.TryGetValue(name, out var value))
				{
					break;
				}
				try
				{
					return new Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent((ManagementObject)value.LateBoundObject.Clone());
				}
				catch (ObjectDisposedException)
				{
				}
			}
			CreateManagementAgents(base.UserProfileApplication);
		}
		return null;
	}

	internal void RecycleManagementAgents()
	{
		managementAgentsNeedRecycling = true;
	}

	private void CreateManagementAgents(Microsoft.Office.Server.Administration.UserProfileApplication upa)
	{
		if (managementAgents != null)
		{
			return;
		}
		IDictionary<string, Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent> dictionary = new Dictionary<string, Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent>();
		string iLMMachineName = upa.ILMMachineName;
		if (!string.IsNullOrEmpty(iLMMachineName))
		{
			try
			{
				Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent.ManagementAgentCollection instances = Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent.GetInstances(upa.ILMMachineName);
				foreach (Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent item in instances)
				{
					dictionary.Add(item.Name, item);
				}
			}
			catch (ManagementException ex)
			{
				switch (ex.ErrorCode)
				{
				default:
					throw;
				case ManagementStatus.NotFound:
				case ManagementStatus.TypeMismatch:
				case ManagementStatus.NotAvailable:
				case ManagementStatus.NotSupported:
				case ManagementStatus.InvalidSuperclass:
				case ManagementStatus.InvalidNamespace:
				case ManagementStatus.InvalidObject:
				case ManagementStatus.InvalidClass:
				case ManagementStatus.ProviderNotFound:
				case ManagementStatus.InvalidCimType:
				case ManagementStatus.InvalidObjectPath:
				case ManagementStatus.UnknownObjectType:
					break;
				}
			}
		}
		if (Interlocked.CompareExchange(ref managementAgents, dictionary, null) != null)
		{
			DisposeManagementAgentCollection(dictionary.Values);
		}
	}

	private void DisposeManagementAgents()
	{
		IDictionary<string, Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent> dictionary = Interlocked.Exchange(ref managementAgents, null);
		if (dictionary != null)
		{
			DisposeManagementAgentCollection(dictionary.Values);
		}
	}

	private static void DisposeManagementAgentCollection(ICollection<Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent> mas)
	{
		foreach (Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent ma in mas)
		{
			ma.Dispose();
		}
	}

	private void CreateSteps()
	{
		steps = new List<SyncJobStep>();
		bool flag = base.JobState != null;
		try
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = base.UserProfileApplication;
			if (!userProfileApplication.IsIlmFullyConfigured)
			{
				throw new InvalidOperationException();
			}
			userProfileApplication.SetupResourceManagementDll();
			SyncJobStep parent = new Microsoft.Office.Server.UserProfiles.CleanupHistoryStep(this, KeepHistoryInterval == int.MaxValue);
			SyncJobStep parent2 = new Microsoft.Office.Server.UserProfiles.PostProcessingStep(this, !runOnceAsFullSync && !RunAsFullImport.Contains("MOSS"), SynchronizationStage.PreProcessing);
			SyncJobStep syncJobStep = new Microsoft.Office.Server.UserProfiles.PostProcessingStep(this, disabled: false, SynchronizationStage.PostProcessing);
			CreateManagementAgents(userProfileApplication);
			foreach (KeyValuePair<string, Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent> managementAgent in managementAgents)
			{
				string key = managementAgent.Key;
				if (!key.StartsWith("MOSS", StringComparison.OrdinalIgnoreCase))
				{
					continue;
				}
				int num = key.IndexOf('-');
				if (num < 0)
				{
					continue;
				}
				string text = ((num != "MOSS".Length) ? key.Substring(checked(num + 1)) : "MOSS");
				GetSynchronizationStages(key, out var importStage, out var syncStage, out var exportStage);
				if (importStage == SynchronizationStage.None)
				{
					continue;
				}
				bool flag2 = !flag;
				if (flag)
				{
					bool flag3 = int.Parse(managementAgent.Value.NumCSObjects(), CultureInfo.InvariantCulture) == 0;
					if ((runOnceAsFullSync || flag3) && RunAsFullImport.Add(text))
					{
						statusChanged = true;
					}
					if (runOnceAsFullSync)
					{
						RunAsFullSync.Add(text);
					}
					switch (importStage)
					{
					case SynchronizationStage.BusinessDataCatalogImport:
						flag2 = userProfileApplication.SkipBDCImport;
						break;
					case SynchronizationStage.MossImport:
						if (base.JobState["DisableMossSteps"] == null)
						{
							if (flag3)
							{
								base.JobState["DisableMossSteps"] = 1;
								flag2 = true;
							}
						}
						else
						{
							flag2 = true;
						}
						break;
					}
				}
				SyncJobStep syncJobStep2 = null;
				SyncJobStep syncJobStep3 = null;
				SyncJobStep syncJobStep4 = null;
				SyncJobStep syncJobStep5 = null;
				SyncJobStep syncJobStep6 = null;
				MAConfiguration mAConfiguration = new MAConfiguration(new Guid(managementAgent.Value.Guid));
				foreach (MARunData maRunDatum in mAConfiguration.MaRunData)
				{
					string name = maRunDatum.Name;
					if (name.Contains("FULLIMPORT"))
					{
						syncJobStep2 = new Microsoft.Office.Server.UserProfiles.FimStep(this, flag2 || !RunAsFullImport.Contains(text), MakeFull(importStage), text, key, name);
						syncJobStep2.AddDependency(parent);
						if (importStage == SynchronizationStage.MossImport)
						{
							syncJobStep2.AddDependency(parent2);
						}
					}
					else if (name.Contains("DELTAIMPORT"))
					{
						syncJobStep3 = new Microsoft.Office.Server.UserProfiles.FimStep(this, flag2 || RunAsFullImport.Contains(text), importStage, text, key, name);
						syncJobStep3.AddDependency(parent);
					}
					else if (name.Contains("FULLSYNC"))
					{
						syncJobStep4 = new Microsoft.Office.Server.UserProfiles.FimStep(this, flag2 || !RunAsFullSync.Contains(text), MakeFull(syncStage), text, key, name);
					}
					else if (name.Contains("DELTASYNC"))
					{
						syncJobStep5 = new Microsoft.Office.Server.UserProfiles.FimStep(this, flag2 || RunAsFullSync.Contains(text), syncStage, text, key, name);
					}
					else if (name.Contains("EXPORT") && exportStage != SynchronizationStage.None)
					{
						IList<ExportFlow> exportAttributeFlow = mAConfiguration.ExportAttributeFlow;
						syncJobStep6 = new Microsoft.Office.Server.UserProfiles.FimStep(this, exportAttributeFlow.Count == 0, exportStage, text, key, name);
						if (exportStage == SynchronizationStage.MossExport)
						{
							syncJobStep.AddDependency(syncJobStep6);
						}
					}
				}
				if (flag)
				{
					syncJobStep2?.AddDependency(syncJobStep3);
					if (syncJobStep4 != null)
					{
						syncJobStep4.AddDependency(syncJobStep2);
						syncJobStep4.AddDependency(syncJobStep3);
					}
					if (syncJobStep5 != null)
					{
						syncJobStep5.AddDependency(syncJobStep2);
						syncJobStep5.AddDependency(syncJobStep3);
					}
					if (syncJobStep6 != null)
					{
						syncJobStep6.AddDependency(syncJobStep4);
						syncJobStep6.AddDependency(syncJobStep5);
					}
				}
			}
			if (flag && runOnceAsFullSync)
			{
				runOnceAsFullSync = false;
				statusChanged = true;
			}
			SetRunStatus();
		}
		catch (Exception)
		{
			steps = null;
			DisposeManagementAgents();
			throw;
		}
	}

	private void SetRunStatus()
	{
		lock (syncRuns)
		{
			foreach (SynchronizationRunStatus syncRun in syncRuns)
			{
				bool flag = syncRun.State == SynchronizationState.Idle && !string.IsNullOrEmpty(syncRun.connName) && syncRun.Stage == MakeFull(syncRun.Stage);
				bool flag2 = false;
				bool flag3 = false;
				foreach (SyncJobStep step in steps)
				{
					if (string.Compare(step.Name, syncRun.connName, StringComparison.OrdinalIgnoreCase) != 0)
					{
						continue;
					}
					if (step.Stage == syncRun.Stage)
					{
						step.SetRunStatus(syncRun);
						flag2 = true;
						if (!flag || flag3)
						{
							break;
						}
					}
					else if (flag && MakeFull(step.Stage) == syncRun.Stage)
					{
						step.SetRunStatus(syncRun);
						flag3 = true;
						if (flag2)
						{
							break;
						}
					}
				}
				if (!flag2 && syncRun.State == SynchronizationState.Running)
				{
					syncRun.state = 2;
					syncRun.endTime = DateTime.UtcNow;
					statusChanged = true;
				}
			}
		}
	}

	private void SaveStatus()
	{
		if (!statusChanged)
		{
			if (lastStatusUpdate >= DateTime.UtcNow.AddSeconds(-30.0))
			{
				return;
			}
			statusChanged = true;
		}
		Microsoft.Office.Server.UserProfiles.UserProfileImportJob userProfileImportJob = this;
		while (true)
		{
			try
			{
				userProfileImportJob.lastStatusUpdate = DateTime.UtcNow;
				userProfileImportJob.Update();
			}
			catch (SPUpdatedConcurrencyException)
			{
				userProfileImportJob = (Microsoft.Office.Server.UserProfiles.UserProfileImportJob)Clone();
				lock (syncRuns)
				{
					userProfileImportJob.syncRuns = syncRuns;
					userProfileImportJob.runOnceAsFullSync = runOnceAsFullSync;
					userProfileImportJob.lastRunFailed = lastRunFailed;
					MergeSets(originalRunAsFullImport, runAsFullImport, userProfileImportJob.runAsFullImport);
					MergeSets(originalRunAsFullSync, runAsFullSync, userProfileImportJob.runAsFullSync);
				}
				continue;
			}
			break;
		}
		statusChanged = false;
		runAsFullImport = userProfileImportJob.runAsFullImport;
		runAsFullSync = userProfileImportJob.runAsFullSync;
		originalRunAsFullImport = new HashSet<string>(runAsFullImport);
		originalRunAsFullSync = new HashSet<string>(runAsFullSync);
	}

	private static void MergeSets(HashSet<string> originalSet, HashSet<string> thisSet, HashSet<string> targetSet)
	{
		foreach (string item in originalSet)
		{
			if (!thisSet.Contains(item))
			{
				targetSet.Remove(item);
			}
		}
		foreach (string item2 in thisSet)
		{
			if (!originalSet.Contains(item2))
			{
				targetSet.Add(item2);
			}
		}
	}

	private static void GetSynchronizationStages(string maName, out SynchronizationStage importStage, out SynchronizationStage syncStage, out SynchronizationStage exportStage)
	{
		if (maName.StartsWith("MOSS-", StringComparison.OrdinalIgnoreCase))
		{
			importStage = SynchronizationStage.MossImport;
			syncStage = SynchronizationStage.MossSync;
			syncStage = SynchronizationStage.MossSync;
			exportStage = SynchronizationStage.MossExport;
		}
		else if (maName.StartsWith("MOSSBDC-", StringComparison.OrdinalIgnoreCase))
		{
			importStage = SynchronizationStage.BusinessDataCatalogImport;
			syncStage = SynchronizationStage.BusinessDataCatalogSync;
			exportStage = SynchronizationStage.None;
		}
		else if (maName.StartsWith("MOSSAD-", StringComparison.OrdinalIgnoreCase))
		{
			importStage = SynchronizationStage.ActiveDirectoryImport;
			syncStage = SynchronizationStage.ActiveDirectorySync;
			exportStage = SynchronizationStage.ActiveDirectoryExport;
		}
		else if (maName.StartsWith("MOSSADL-", StringComparison.OrdinalIgnoreCase))
		{
			importStage = SynchronizationStage.ActiveDirectoryImport;
			syncStage = SynchronizationStage.ActiveDirectorySync;
			exportStage = SynchronizationStage.ActiveDirectoryExport;
		}
		else if (maName.StartsWith("MOSSADR-", StringComparison.OrdinalIgnoreCase))
		{
			importStage = SynchronizationStage.ActiveDirectoryImport;
			syncStage = SynchronizationStage.ActiveDirectoryResourceSync;
			exportStage = SynchronizationStage.ActiveDirectoryExport;
		}
		else if (maName.StartsWith("MOSSLDAP-", StringComparison.OrdinalIgnoreCase))
		{
			importStage = SynchronizationStage.LdapDirectoryImport;
			syncStage = SynchronizationStage.LdapDirectorySync;
			exportStage = SynchronizationStage.LdapDirectoryExport;
		}
		else
		{
			importStage = SynchronizationStage.None;
			syncStage = SynchronizationStage.None;
			exportStage = SynchronizationStage.None;
		}
	}

	internal static SynchronizationStage MakeFull(SynchronizationStage stage)
	{
		return stage switch
		{
			SynchronizationStage.ActiveDirectoryImport => SynchronizationStage.ActiveDirectoryFullImport, 
			SynchronizationStage.ActiveDirectorySync => SynchronizationStage.ActiveDirectoryFullSync, 
			SynchronizationStage.ActiveDirectoryResourceSync => SynchronizationStage.ActiveDirectoryResourceFullSync, 
			SynchronizationStage.BusinessDataCatalogImport => SynchronizationStage.BusinessDataCatalogFullImport, 
			SynchronizationStage.BusinessDataCatalogSync => SynchronizationStage.BusinessDataCatalogFullSync, 
			SynchronizationStage.LdapDirectoryImport => SynchronizationStage.LdapDirectoryFullImport, 
			SynchronizationStage.LdapDirectorySync => SynchronizationStage.LdapDirectoryFullSync, 
			SynchronizationStage.MossImport => SynchronizationStage.MossFullImport, 
			SynchronizationStage.MossSync => SynchronizationStage.MossFullSync, 
			_ => stage, 
		};
	}

	private void AddStageDependency(SynchronizationStage stage, SynchronizationStage dependsOn)
	{
		stage = MakeFull(stage);
		dependsOn = MakeFull(dependsOn);
		foreach (SyncJobStep step in steps)
		{
			if (MakeFull(step.Stage) != stage)
			{
				continue;
			}
			foreach (SyncJobStep step2 in steps)
			{
				if (MakeFull(step2.Stage) == dependsOn)
				{
					step.AddDependency(step2);
				}
			}
		}
	}

	private void AddMossDependenciesIfExportEnabled(SynchronizationStage importStage, SynchronizationStage exportStage)
	{
		foreach (SyncJobStep step in steps)
		{
			if (step.Stage == exportStage)
			{
				if (!step.Disabled)
				{
					AddStageDependency(SynchronizationStage.MossSync, importStage);
					AddStageDependency(exportStage, SynchronizationStage.MossSync);
				}
				break;
			}
		}
	}

	private bool RunOnePass()
	{
		bool flag = false;
		bool flag2 = base.JobState != null && base.UserProfileApplication.SynchronizationRunStopping;
		bool flag3 = flag2 || base.JobState == null || base.JobState.ShouldStop;
		checked
		{
			for (int i = 0; i < steps.Count; i++)
			{
				SyncJobStep syncJobStep = steps[i];
				if (syncJobStep.State == SynchronizationState.Running)
				{
					syncJobStep.UpdateRunStatus();
					if (syncJobStep.State == SynchronizationState.Running)
					{
						if (flag2)
						{
							syncJobStep.CancelStep();
						}
						flag = true;
						continue;
					}
				}
				syncJobStep.DeallocateResources();
				if (syncJobStep.StepFinished())
				{
					steps.RemoveAt(i);
					i--;
				}
				else if (!flag3 && syncJobStep.CanRunNow() && syncJobStep.AllocateResources(forceAllocation: false))
				{
					syncJobStep.StartExecution();
					statusChanged = true;
				}
			}
			if (flag)
			{
				return true;
			}
			if (steps.Count == 0)
			{
				return false;
			}
			return !flag3;
		}
	}
}
