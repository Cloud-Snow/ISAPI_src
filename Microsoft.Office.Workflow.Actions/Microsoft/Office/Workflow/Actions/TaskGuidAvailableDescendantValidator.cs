using System;

namespace Microsoft.Office.Workflow.Actions;

internal class TaskGuidAvailableDescendantValidator : BaseRequiredDescendantOfValidator
{
	protected override Type[] PossibleAncestorTypes()
	{
		return new Type[2]
		{
			typeof(OnTaskPending),
			typeof(OnTaskExpired)
		};
	}
}
