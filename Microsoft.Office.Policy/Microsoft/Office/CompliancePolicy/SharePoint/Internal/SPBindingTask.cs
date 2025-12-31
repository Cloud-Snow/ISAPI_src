using System;
using Microsoft.Office.CompliancePolicy.ComplianceTask;
using Microsoft.Office.CompliancePolicy.Dar;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.Office.CompliancePolicy.PolicySync;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.CompliancePolicy.SharePoint.Internal;

internal sealed class SPBindingTask : BindingTask
{
	protected override TimeSpan QueryBasedBindingUnApplicationRetryInterval
	{
		get
		{
			if (SPGlobal.IsSPO)
			{
				return TimeSpan.FromMinutes(30.0);
			}
			return TimeSpan.FromHours(6.0);
		}
	}

	public override void CompleteTask(DarTaskManager darTaskManager)
	{
		base.CompleteTask(darTaskManager);
		if (Utility.IsSPOOrDlpEnableHybrid())
		{
			return;
		}
		UnifiedPolicyStatus triggerObjectStatus = base.Bindings.TriggerObjectStatus;
		if (!IsPolicyUnapplicationSuccess())
		{
			ULS.SendTraceTag(17429312u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "BindingTask has failed to un-apply policies for the change: {0} {1}", triggerObjectStatus.ObjectType, triggerObjectStatus.ObjectId);
			return;
		}
		try
		{
			using PolicyConfigProvider policyConfigProvider = ComplianceServiceProvider.GetPolicyStore(base.TenantId);
			PolicyConfigBase policyConfigBase = TryGetTriggerObject(triggerObjectStatus, policyConfigProvider);
			if (policyConfigBase != null)
			{
				if (policyConfigBase is PolicyDefinitionConfig)
				{
					policyConfigProvider.CascadeMarkDelete((PolicyDefinitionConfig)policyConfigBase);
				}
				else
				{
					policyConfigProvider.MarkDelete(policyConfigBase);
				}
				policyConfigProvider.Delete(policyConfigBase);
			}
			else
			{
				ULS.SendTraceTag(17429313u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Object deletion is skipped at the end of BindingTask");
			}
		}
		catch (PolicyConfigProviderTransientException ex)
		{
			throw new ComplianceTaskTransientException(ex.Message, ex, UnifiedPolicyErrorCode.InternalError);
		}
		catch (PolicyConfigProviderPermanentException ex2)
		{
			throw new ComplianceTaskPermanentException(ex2.Message, ex2, UnifiedPolicyErrorCode.InternalError);
		}
	}

	internal bool IsPolicyUnapplicationSuccess()
	{
		return base.Bindings.TriggerObjectStatus.Mode == Mode.Deleted;
	}

	internal PolicyConfigBase TryGetTriggerObject(UnifiedPolicyStatus objectStatus, PolicyConfigProvider dalProvider)
	{
		PolicyConfigBase result = null;
		switch (objectStatus.ObjectType)
		{
		case ConfigurationObjectType.Policy:
		{
			PolicyDefinitionConfig policyDefinition2 = ((SPPolicyStore)dalProvider).GetPolicyDefinition(objectStatus.ObjectId, throwIfNull: false);
			if (policyDefinition2 != null && policyDefinition2.Scenario == PolicyScenario.Dlp)
			{
				result = policyDefinition2;
			}
			break;
		}
		case ConfigurationObjectType.Scope:
		{
			PolicyDefinitionConfig policyDefinition = ((SPPolicyStore)dalProvider).GetPolicyDefinition(objectStatus.ParentObjectId.Value, throwIfNull: false);
			if (policyDefinition != null && policyDefinition.Scenario == PolicyScenario.Dlp)
			{
				result = ((SPPolicyStore)dalProvider).GetPolicyBinding(objectStatus.ObjectId, throwIfNull: false);
			}
			break;
		}
		default:
			ULS.SendTraceTag(17429314u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, $"Unexpected: BindingTask is requested to delete {objectStatus.ObjectType} {objectStatus.ObjectId}");
			break;
		}
		return result;
	}
}
