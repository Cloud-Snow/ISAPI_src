using System;
using System.Security.Permissions;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.Office.CompliancePolicy.PolicySync;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.CompliancePolicy.SharePoint.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public abstract class SyncTimerJobBase : SPWorkItemJobDefinition
{
	[Persisted]
	private string strConfig;

	private SPSyncAgentConfiguration omConfig;

	public SPSyncAgentConfiguration Configuration
	{
		get
		{
			if (omConfig == null && !string.IsNullOrEmpty(strConfig))
			{
				omConfig = (SPSyncAgentConfiguration)SPComplianceUtility.StringToObject(strConfig);
			}
			return omConfig;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("Configuration");
			}
			omConfig = value;
			strConfig = SPComplianceUtility.ObjectToString(omConfig);
		}
	}

	public override bool AutoDeleteWorkItemWhenException => false;

	protected abstract int WorkItemsPerJob { get; }

	protected SyncTimerJobBase()
	{
	}

	protected SyncTimerJobBase(string jobName, SPWebApplication webApp, SPSyncAgentConfiguration configuration)
		: base(jobName, webApp, SPJobLockType.ContentDatabase)
	{
		if (configuration == null)
		{
			throw new ArgumentNullException("configuration");
		}
		Configuration = configuration;
	}

	protected override bool ProcessWorkItems(SPContentDatabase contentDatabase, SPWorkItemCollection workItems, SPJobState jobState)
	{
		bool result = true;
		if (!SPComplianceUtility.IsUnifiedPolicySyncFlightEnabled())
		{
			string resourceString = Utility.GetResourceString(PolicyResourceManager.Ids.IPUnifiedPolicySync_FeatureDisabled);
			ULS.SendTraceTag(4822542u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "UnifiedPolicySyncError: " + resourceString);
			return false;
		}
		GrayException.Initialize(null, delegate(Exception ex3)
		{
			ULS.SendExceptionTag(4822543u, ULSCat.msoulscat_DLC_Policy, ex3);
		});
		SPPerfCounterProvider perfCounterProvider = null;
		try
		{
			GrayException.MapAndReportGrayExceptions(delegate
			{
				try
				{
					perfCounterProvider = new SPPerfCounterProvider(base.WebApplication.Name, base.WebApplication.Id);
					SyncAgentContext syncAgentContext = new SyncAgentContext(Configuration, new SPCredentialsFactory(), new TenantInfoProviderFactory(), PolicyConfigProviderManager<SPPolicyConfigProviderManager>.Instance, new SPHostStateProvider(jobState), new SPExecutionLog(), MonitoringEventPublisher.Instance, perfCounterProvider);
					PersistentWorkItemQueueProvider persistentWorkItemQueueProvider = PersistentWorkItemQueueProvider.CreateForTimerJob(workItems, Configuration.MaxQueueLength);
					SerializedJobDispatcher serializedJobDispatcher = new SerializedJobDispatcher(syncAgentContext, WorkItemsPerJob);
					MemoryWorkItemQueueProvider memoryWorkItemQueueProvider = new MemoryWorkItemQueueProvider(persistentWorkItemQueueProvider, serializedJobDispatcher, syncAgentContext);
					SerializedJobDispatcher serializedJobDispatcher2 = null;
					MemoryWorkItemQueueProvider memoryWorkItemQueueProvider2 = null;
					if (this is UnifiedPolicySyncTimerJob)
					{
						serializedJobDispatcher2 = new SerializedJobDispatcher(syncAgentContext, WorkItemsPerJob);
						memoryWorkItemQueueProvider2 = new MemoryWorkItemQueueProvider(persistentWorkItemQueueProvider, serializedJobDispatcher2, syncAgentContext);
					}
					bool flag = true;
					foreach (SPWorkItem workItem in workItems)
					{
						byte[] binaryPayload = workItem.BinaryPayload;
						WorkItemBase workItemBase = WorkItemBase.Deserialize(binaryPayload);
						workItemBase.WorkItemId = workItem.Id.ToString();
						workItemBase.HasPersistentBackUp = true;
						try
						{
							if (this is UnifiedPolicySyncTimerJob && ((SyncWorkItem)workItemBase).Workload == Workload.OneDriveForBusiness)
							{
								memoryWorkItemQueueProvider2.Enqueue(workItemBase);
							}
							else
							{
								memoryWorkItemQueueProvider.Enqueue(workItemBase);
							}
						}
						catch (SyncAgentExceptionBase syncAgentExceptionBase)
						{
							switch (syncAgentExceptionBase.ErrorCode)
							{
							case SyncAgentErrorCode.EnqueueErrorMergeConflict:
								workItemBase.ExecuteTimeUTC = DateTime.UtcNow + Configuration.RetryStrategy.GetRetryInterval(workItemBase.TryCount);
								persistentWorkItemQueueProvider.Update(workItemBase);
								break;
							case SyncAgentErrorCode.EnqueueErrorQueueFull:
								flag = false;
								ULS.SendTraceTag(4822544u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicySyncError: {0} batch fetch limit configuration error: more work items than one job iteration could handle. Leave to next iteration.", DisplayName, syncAgentExceptionBase.Message, syncAgentExceptionBase.StackTrace);
								break;
							case SyncAgentErrorCode.EnqueueErrorShutDown:
								flag = false;
								result = false;
								break;
							case SyncAgentErrorCode.EnqueueErrorItemFailure:
								result = false;
								throw;
							default:
								result = false;
								throw;
							}
						}
						if (!flag)
						{
							break;
						}
					}
					if (result)
					{
						serializedJobDispatcher.Dispatch(null);
						serializedJobDispatcher2?.Dispatch(null);
					}
				}
				catch (SyncAgentExceptionBase syncAgentExceptionBase2)
				{
					ULS.SendTraceTag(4822545u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicySyncError: {0} job fails with Exception {1}: {2}", DisplayName, syncAgentExceptionBase2.Message, syncAgentExceptionBase2.StackTrace);
					throw;
				}
			});
		}
		catch (GrayException ex)
		{
			SyncAgentPermanentException ex2 = new SyncAgentPermanentException(ex.Message, ex, isPerObjectException: false);
			ULS.SendTraceTag(4822546u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicySyncError: {0} job fails with Exception {1}: {2}", DisplayName, ex2.Message, ex2.StackTrace);
			throw ex2;
		}
		return result;
	}
}
