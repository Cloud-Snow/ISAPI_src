using System.Collections.Generic;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPRecycleAction : Action
{
	public const string ActionName = "RetentionRecycle";

	public override string Name => "RetentionRecycle";

	public SPRecycleAction()
		: base(new List<Argument>())
	{
	}

	protected override ExecutionControl OnExecute(PolicyEvaluationContext context)
	{
		return SPDeleteAction.Delete(context, recycle: true);
	}
}
