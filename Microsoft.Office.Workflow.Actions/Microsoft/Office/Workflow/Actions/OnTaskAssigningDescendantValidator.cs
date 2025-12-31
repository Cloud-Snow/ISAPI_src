using System;

namespace Microsoft.Office.Workflow.Actions;

public class OnTaskAssigningDescendantValidator : BaseRequiredDescendantOfValidator
{
	protected override Type[] PossibleAncestorTypes()
	{
		return new Type[1] { typeof(OnTaskAssigning) };
	}
}
