using System;
using System.Security.Permissions;
using Microsoft.Office.CompliancePolicy.SharePoint;
using Microsoft.Office.CompliancePolicy.SharePoint.Internal;
using Microsoft.Office.RecordsManagement.SearchAndProcess;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.RecordsManagement.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchAndProcessFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (properties.Feature == null)
		{
			throw new ArgumentException("properties");
		}
		SPWebApplication wa = properties.Feature.Parent as SPWebApplication;
		ProvisionDefaultTimerJobs(wa);
	}

	internal static void ProvisionDefaultTimerJobs(SPWebApplication wa)
	{
		if (wa == null)
		{
			throw new ArgumentNullException("wa");
		}
		if (!(wa is SPAdministrationWebApplication))
		{
			PolicyConfigService.EnsureJobDefinitionDefaultSchedule(wa, "PolicyUpdateProcessing");
			PolicyConfigService.EnsureJobDefinitionDefaultSchedule(wa, "ExpirationProcessing");
			PolicyConfigService.EnsureJobDefinitionDefaultSchedule(wa, "SearchAndProcess");
			PolicyConfigService.EnsureJobDefinitionDefaultSchedule(wa, "HoldProcessing");
			PolicyConfigService.EnsureJobDefinitionDefaultSchedule(wa, "RouterProcessingJob");
			PolicyConfigService.EnsureJobDefinitionDefaultSchedule(wa, "ProjectPolicyTeamMailBoxJob");
			PolicyConfigService.EnsureJobDefinitionDefaultSchedule(wa, "PreservationProcessingJob");
			PolicyConfigService.EnsureJobDefinitionDefaultSchedule(wa, "PolicyProcessing");
			PolicyConfigService.EnsureJobDefinitionDefaultSchedule(wa, "HiPriPolicyProcessing");
			PolicyConfigService.EnsureJobDefinitionDefaultSchedule(wa, "DarProcessing");
			if (SPGlobal.IsSPO)
			{
				PolicyConfigService.EnsureJobDefinitionDefaultSchedule(wa, "DarMaintenanceJob");
			}
			PolicyConfigService.EnsureJobDefinitionDefaultSchedule(wa, "DarTaskHouseKeeping");
			if (SPGlobal.IsSPO)
			{
				PolicyConfigService.EnsureJobDefinitionDefaultSchedule(wa, "UnifiedPolicySyncJob");
			}
			else
			{
				PolicyConfigService.EnsureJobDefinitionDefaultSchedule(wa, "UnifiedPolicyOnPremSyncTimerJob");
			}
			PolicyConfigService.EnsureJobDefinitionDefaultSchedule(wa, "UnifiedPolicySyncStatusUpdateJob");
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		SPWebApplication webApp = properties.Feature.Parent as SPWebApplication;
		TimerJobUtility.RemoveJobDefinition<SearchAndProcessWIJD>(webApp, SearchAndProcessWIJD.SearchAndProcessJobName);
		TimerJobUtility.RemoveJobDefinition<PolicyProcessingJobDefinition>(webApp, "PolicyProcessing");
		TimerJobUtility.RemoveJobDefinition<DarProcessingJobDefinition>(webApp, "DarProcessing");
		TimerJobUtility.RemoveJobDefinition<DarTaskHouseKeepingJobDefinition>(webApp, "DarTaskHouseKeeping");
		TimerJobUtility.RemoveJobDefinition<HiPriPolicyProcessingJobDefinition>(webApp, "HiPriPolicyProcessing");
		if (SPGlobal.IsSPO)
		{
			TimerJobUtility.RemoveJobDefinition<SPDarMaintenanceJobDefinition>(webApp, "DarMaintenanceJob");
			TimerJobUtility.RemoveJobDefinition<UnifiedPolicySyncTimerJob>(webApp, "UnifiedPolicySyncJob");
		}
		else
		{
			TimerJobUtility.RemoveJobDefinition<UnifiedPolicyOnPremSyncTimerJob>(webApp, "UnifiedPolicyOnPremSyncTimerJob");
		}
		TimerJobUtility.RemoveJobDefinition<UnifiedPolicySyncStatusUpdateTimerJob>(webApp, "UnifiedPolicySyncStatusUpdateJob");
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}
}
