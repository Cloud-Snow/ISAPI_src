using System;

namespace Microsoft.Office.Workflow.Actions;

public class OfficeTaskChildValidator : BaseRequiredChildOfValidator
{
	protected override Type RequiredParentType => typeof(OfficeTask);
}
