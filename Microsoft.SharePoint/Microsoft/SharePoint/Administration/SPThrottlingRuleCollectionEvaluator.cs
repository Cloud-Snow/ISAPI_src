using System.Web;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal class SPThrottlingRuleCollectionEvaluator : SPRequestManagementRuleEvaluator<SPThrottlingRule>
{
	public SPThrottlingRuleCollectionEvaluator(SPRequestManagementSettings settings)
		: base(settings)
	{
	}

	internal SPRoutingTargetCollection EvaluateThrottlingRules(HttpRequest request, SPRoutingTargetCollection targets)
	{
		if (targets.Count == 0)
		{
			return targets;
		}
		SPRoutingTargetCollection sPRoutingTargetCollection = new SPRoutingTargetCollection();
		int num = int.MaxValue;
		using (new SPMonitoredScope("Throttling Evaluation"))
		{
			num = GetThreshold(request);
		}
		ULS.SendTraceTag(2229786u, ULSCat.msoulscat_WSS_RequestManagement, ULSTraceLevel.Verbose, "Lowest threshold after evaluating rules '{0}'", num);
		string usageLimitData = null;
		if (num != 0)
		{
			foreach (SPRoutingMachineInfo target in targets)
			{
				SPRoutingMachineHealthData healthDataForMachine = m_Settings.RoutingMachineHealth.GetHealthDataForMachine(target);
				if (healthDataForMachine != null && healthDataForMachine.MachineHealth >= num)
				{
					usageLimitData = string.Format("Type=\"{0}\", Threshold=\"{1}\", Health=\"{2}\"", "RequestManagement", num, healthDataForMachine.MachineHealth);
					ULS.SendTraceTag(2229787u, ULSCat.msoulscat_WSS_RequestManagement, ULSTraceLevel.Verbose, "Throttling machine '{0}' with health score '{1}' based on threshold value of '{2}'", target.Name, healthDataForMachine.MachineHealth, num);
				}
				else
				{
					sPRoutingTargetCollection.Ensure(target);
				}
			}
		}
		else
		{
			usageLimitData = string.Format("Type=\"{0}\", Threshold=\"{1}\"", "RequestManagement", 0);
		}
		if (sPRoutingTargetCollection.Count == 0 && SPRequestUsageMonitoredScope.Local != null)
		{
			SPRequestUsageMonitoredScope.Local.UsageLimitData = usageLimitData;
		}
		return sPRoutingTargetCollection;
	}

	internal int GetThreshold(HttpRequest request)
	{
		EnsureFreshData();
		int num = int.MaxValue;
		foreach (int key in m_LookupHelpers.Keys)
		{
			ULS.SendTraceTag(1120195u, ULSCat.msoulscat_WSS_RequestManagement, ULSTraceLevel.VerboseEx, "Evaluating rules for execution group '{0}'", key);
			if (m_LookupHelpers[key] is SPThrottlingRuleLookupHelper sPThrottlingRuleLookupHelper)
			{
				num = sPThrottlingRuleLookupHelper.GetThreshold(request);
				if (num != int.MaxValue)
				{
					ULS.SendTraceTag(1120196u, ULSCat.msoulscat_WSS_RequestManagement, ULSTraceLevel.VerboseEx, "Found matching rule in execution group '{0}'", key);
					break;
				}
			}
		}
		return num;
	}

	protected override SPRequestManagementRuleLookupHelper<SPThrottlingRule> CreateLookupHelper()
	{
		return new SPThrottlingRuleLookupHelper(m_Settings);
	}

	protected override SPRequestManagementRuleCollection<SPThrottlingRule> GetPersistedRules()
	{
		return m_Settings.ThrottlingRules;
	}

	protected override bool IsUpdateEnabled()
	{
		if (m_Settings.ThrottlingEnabled)
		{
			return m_Settings.IsRequestManagementServiceOnline();
		}
		return false;
	}
}
