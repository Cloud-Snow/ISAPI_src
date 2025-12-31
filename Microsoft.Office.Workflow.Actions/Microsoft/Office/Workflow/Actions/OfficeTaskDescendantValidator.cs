using System;

namespace Microsoft.Office.Workflow.Actions;

public class OfficeTaskDescendantValidator : BaseRequiredDescendantOfValidator
{
	protected override Type[] PossibleAncestorTypes()
	{
		return new Type[1] { typeof(OfficeTask) };
	}
}
