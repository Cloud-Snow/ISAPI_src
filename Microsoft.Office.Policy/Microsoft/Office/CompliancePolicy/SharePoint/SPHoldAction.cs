using System.Collections.Generic;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

internal class SPHoldAction : HoldAction
{
	public SPHoldAction(List<Argument> arguments, string externalName = null)
		: base(arguments, externalName)
	{
	}
}
