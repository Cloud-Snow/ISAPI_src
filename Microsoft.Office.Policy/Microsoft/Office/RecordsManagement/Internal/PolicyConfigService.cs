using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.Office.CompliancePolicy.SharePoint;
using Microsoft.Office.CompliancePolicy.SharePoint.Internal;
using Microsoft.Office.RecordsManagement.InformationPolicy;
using Microsoft.Office.RecordsManagement.Preservation;
using Microsoft.Office.RecordsManagement.SearchAndProcess;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Workflow;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.RecordsManagement.Internal;

[Guid("737317AA-5F24-4b95-A9F8-EFD60ADE89E0")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class PolicyConfigService : SPService
{
	[Persisted]
	internal Dictionary<string, string> m_featuresList;

	[Persisted]
	internal Dictionary<string, string> m_resourcesList;

	public static string ServiceName => "PolicyConfigService";

	public override string TypeName => Utility.GetResourceString(PolicyResourceManager.Ids.PolicyConfigServiceInstanceTypeName);

	public override string DisplayName => Utility.GetResourceString(PolicyResourceManager.Ids.PolicyConfigServiceInstanceDisplayName);

	public override string Description => Utility.GetResourceString(PolicyResourceManager.Ids.PolicyConfigServiceDescription);

	public override bool Hidden => true;

	public PolicyConfigService()
	{
		m_featuresList = new Dictionary<string, string>();
		m_resourcesList = new Dictionary<string, string>();
	}

	public PolicyConfigService(SPFarm farm)
		: base(ServiceName, farm)
	{
	}

	public static void ProvisionPolicy()
	{
		EnsurePolicyConfigServiceProvisioned();
	}

	internal static PolicyConfigService EnsurePolicyConfigServiceProvisioned()
	{
		PolicyConfigService policyConfigService = SPFarm.Local.Services.GetValue<PolicyConfigService>(ServiceName);
		if (policyConfigService == null)
		{
			policyConfigService = new PolicyConfigService(SPFarm.Local);
			policyConfigService.m_featuresList = new Dictionary<string, string>();
			policyConfigService.m_resourcesList = new Dictionary<string, string>();
			policyConfigService.Update();
		}
		PolicyConfigServiceInstance policyConfigServiceInstance = SPServer.Local.ServiceInstances.GetValue<PolicyConfigServiceInstance>(string.Empty);
		if (policyConfigServiceInstance == null)
		{
			policyConfigServiceInstance = new PolicyConfigServiceInstance(string.Empty, SPServer.Local, policyConfigService);
			policyConfigServiceInstance.Update();
		}
		policyConfigService.AutoProvision = true;
		policyConfigService.Update();
		if (policyConfigServiceInstance.ShouldProvision(SPServer.Local.Role))
		{
			policyConfigServiceInstance.Status = SPObjectStatus.Online;
			policyConfigServiceInstance.Update();
		}
		return policyConfigService;
	}

	public static void UnProvisionPolicy()
	{
		PolicyConfigServiceInstance value = SPServer.Local.ServiceInstances.GetValue<PolicyConfigServiceInstance>(string.Empty);
		if (value != null)
		{
			value.Delete();
		}
		PolicyConfigService value2 = SPFarm.Local.Services.GetValue<PolicyConfigService>(ServiceName);
		if (value2 != null)
		{
			value2.Delete();
		}
	}

	internal static SPJobDefinition EnsureJobDefinitionDefaultSchedule(SPWebApplication webApp, string strJobName)
	{
		string empty = string.Empty;
		return EnsureJobDefinitionSchedule(webApp, strJobName, strJobName switch
		{
			"PolicyUpdateProcessing" => "weekly at Fri 23:00:00", 
			"ExpirationProcessing" => "weekly at Sat 23:00:00", 
			"SearchAndProcess" => "daily between 22:30:00 and 23:00:00", 
			"HoldProcessing" => "daily between 23:30:00 and 23:45:00", 
			"RouterProcessingJob" => "daily between 23:30:00 and 23:45:00", 
			"BulkWorkflow" => "daily between 23:00:00 and 23:30:00", 
			"PreservationProcessingJob" => "hourly between 0 and 59", 
			"ProjectPolicyTeamMailBoxJob" => "daily between 01:00:00 and 02:00:00", 
			"PolicyProcessing" => "daily between 03:30:00 and 04:30:00", 
			"HiPriPolicyProcessing" => "every 15 minutes between 0 and 59", 
			"DarTaskHouseKeeping" => "daily between 02:00:00 and 02:30:00", 
			"DarMaintenanceJob" => "daily between 00:30:00 and 01:00:00", 
			"DarProcessing" => "every 10 minutes between 0 and 59", 
			"UnifiedPolicySyncJob" => "every 5 minutes", 
			"UnifiedPolicySyncStatusUpdateJob" => "every 5 minutes", 
			"UnifiedPolicyOnPremSyncTimerJob" => "hourly between 0 and 59", 
			_ => throw new InvalidOperationException(), 
		}, fSetSchedule: false);
	}

	internal static SPJobDefinition EnsureJobDefinitionSchedule(SPWebApplication webApp, string strJobName, string strSchedule, bool fSetSchedule)
	{
		return strJobName switch
		{
			"PolicyUpdateProcessing" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp, "PolicyUpdateProcessing", (SPWebApplication _webApp) => new PolicyUpdatesJobDefinition(_webApp), strSchedule, fSetSchedule), 
			"ExpirationProcessing" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp, "ExpirationProcessing", (SPWebApplication _webApp) => new ExpirationJobDefinition(_webApp), strSchedule, fSetSchedule), 
			"SearchAndProcess" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp, "SearchAndProcess", (SPWebApplication _webApp) => new SearchAndProcessWIJD(_webApp), strSchedule, fSetSchedule), 
			"HoldProcessing" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp, "HoldProcessing", (SPWebApplication _webApp) => new HoldReportJobDefinition(_webApp), strSchedule, fSetSchedule), 
			"RouterProcessingJob" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp, "RouterProcessingJob", (SPWebApplication _webApp) => new RecordsRepositoryJobDefinition(_webApp), strSchedule, fSetSchedule), 
			"BulkWorkflow" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp, "BulkWorkflow", (SPWebApplication _webApp) => new BulkWorkflowWIJD(_webApp), strSchedule, fSetSchedule), 
			"PreservationProcessingJob" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp.WebService, "PreservationProcessingJob", (SPService _service) => new PreservationJobDefinition(_service, null, SPJobLockType.Job), strSchedule, fSetSchedule), 
			"ProjectPolicyTeamMailBoxJob" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp, "ProjectPolicyTeamMailBoxJob", (SPWebApplication _webApp) => new ProjectPolicyTeamMailBoxJobDefinition(_webApp), strSchedule, fSetSchedule), 
			"PolicyProcessing" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp, "PolicyProcessing", (SPWebApplication _webApp) => new PolicyProcessingJobDefinition(_webApp), strSchedule, fSetSchedule), 
			"HiPriPolicyProcessing" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp, "HiPriPolicyProcessing", (SPWebApplication _webApp) => new HiPriPolicyProcessingJobDefinition(_webApp), strSchedule, fSetSchedule), 
			"DarProcessing" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp, "DarProcessing", (SPWebApplication _webApp) => new DarProcessingJobDefinition(_webApp), strSchedule, fSetSchedule), 
			"DarTaskHouseKeeping" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp, "DarTaskHouseKeeping", (SPWebApplication _webApp) => new DarTaskHouseKeepingJobDefinition(_webApp), strSchedule, fSetSchedule), 
			"DarMaintenanceJob" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp, "DarMaintenanceJob", (SPWebApplication _webApp) => new SPDarMaintenanceJobDefinition(_webApp), strSchedule, fSetSchedule), 
			"UnifiedPolicySyncJob" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp, "UnifiedPolicySyncJob", delegate(SPWebApplication _webApp)
			{
				SPSyncAgentConfiguration configuration = new SPSyncAgentConfiguration(3, Workload.SharePoint, asyncCallSyncSvc: false, 10, 1, 1, TimeSpan.FromSeconds(15.0), 5, 5000, reEnqueueNonSuccessWorkItem: false, null, null, "SpoUnifiedPolicySyncAgentCallerId", enablePolicyApplication: true, TimeSpan.FromSeconds(30.0), TimeSpan.FromMinutes(30.0), enableMonitor: true, SPWebService.ContentService.WorkItemEventDeliveryBatchSize, SPWebService.ContentService.WorkItemEventDeliveryBatchSize, string.Empty);
				return new UnifiedPolicySyncTimerJob(_webApp, configuration);
			}, strSchedule, fSetSchedule), 
			"UnifiedPolicySyncStatusUpdateJob" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp, "UnifiedPolicySyncStatusUpdateJob", delegate(SPWebApplication _webApp)
			{
				SPSyncAgentConfiguration configuration = new SPSyncAgentConfiguration(3, SPGlobal.IsSPO ? Workload.SharePoint : Workload.SharePointOnPremises, asyncCallSyncSvc: false, 10, 1, 1, TimeSpan.FromSeconds(15.0), 5, 5000, reEnqueueNonSuccessWorkItem: false, null, null, "SpoUnifiedPolicySyncAgentCallerId", enablePolicyApplication: true, TimeSpan.FromSeconds(30.0), TimeSpan.FromMinutes(30.0), enableMonitor: true, SPWebService.ContentService.WorkItemEventDeliveryBatchSize, SPWebService.ContentService.WorkItemEventDeliveryBatchSize, string.Empty);
				return new UnifiedPolicySyncStatusUpdateTimerJob(_webApp, configuration);
			}, strSchedule, fSetSchedule), 
			"UnifiedPolicyOnPremSyncTimerJob" => TimerJobUtility.EnsureJobDefinitionSchedule(webApp, "UnifiedPolicyOnPremSyncTimerJob", delegate(SPWebApplication _webApp)
			{
				SPSyncAgentConfiguration configuration = new SPSyncAgentConfiguration(3, Workload.SharePointOnPremises, asyncCallSyncSvc: false, 10, 1, 1, TimeSpan.FromSeconds(15.0), 5, 5000, reEnqueueNonSuccessWorkItem: false, null, null, "SpoUnifiedPolicySyncAgentCallerId", enablePolicyApplication: true, TimeSpan.FromSeconds(30.0), TimeSpan.FromMinutes(30.0), enableMonitor: true, 1, 1, string.Empty);
				return new UnifiedPolicyOnPremSyncTimerJob(_webApp, configuration);
			}, strSchedule, fSetSchedule), 
			_ => throw new InvalidOperationException(), 
		};
	}
}
