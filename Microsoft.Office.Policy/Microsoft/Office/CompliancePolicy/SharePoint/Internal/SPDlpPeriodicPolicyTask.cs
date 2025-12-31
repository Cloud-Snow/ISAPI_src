using System;
using Microsoft.Office.CompliancePolicy.ComplianceTask;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;

namespace Microsoft.Office.CompliancePolicy.SharePoint.Internal;

internal class SPDlpPeriodicPolicyTask : DlpPeriodicPolicyTask
{
	protected override Func<PolicyRule, Condition> CreateConditionForAllActionsAppliedFunc => (PolicyRule rule) => GenerateCondition(rule, RuleHashType.AllActions);

	protected override Func<PolicyRule, Condition> CreateConditionForNoActionAppliedFunc => (PolicyRule rule) => GenerateCondition(rule, RuleHashType.NoActions);

	protected override Func<PolicyRule, Condition> CreateConditionForIsOverridenFunc => (PolicyRule rule) => GenerateCondition(rule, RuleHashType.Override);

	protected override Func<PolicyRule, Condition> CreateConditionForRuleAppliedFunc => (PolicyRule rule) => GenerateCondition(rule, RuleHashType.Rule);

	private static Condition GenerateCondition(PolicyRule rule, RuleHashType hashType)
	{
		long num = RuleHashUtility.ComputeHashFromRuleDefinition(rule, hashType);
		return new TextQueryPredicate("PolicyTags:\"" + num + "\"");
	}
}
