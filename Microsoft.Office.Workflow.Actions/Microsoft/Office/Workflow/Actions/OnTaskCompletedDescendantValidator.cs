using System;

namespace Microsoft.Office.Workflow.Actions;

public class OnTaskCompletedDescendantValidator : BaseRequiredDescendantOfValidator
{
	protected override Type[] PossibleAncestorTypes()
	{
		return new Type[1] { typeof(OnTaskCompleted) };
	}
}
