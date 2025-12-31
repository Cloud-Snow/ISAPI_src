using System;

namespace Microsoft.Office.Workflow.Actions;

internal class TaskGuidAndOnTaskCompletedDescendantValidator : BaseRequiredDescendantOfValidator
{
	protected override Type[] PossibleAncestorTypes()
	{
		return new Type[3]
		{
			typeof(OnTaskPending),
			typeof(OnTaskExpired),
			typeof(OnTaskCompleted)
		};
	}
}
