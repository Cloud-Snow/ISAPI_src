using System;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(TaskGuidAvailableDescendantValidator))]
public class RescindTask : Activity
{
	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		Guid taskGuid = Guid.Empty;
		OfficeTaskHelper.GatherTaskGuidAndOfficeTask(this, out taskGuid)?.RescindTask(taskGuid);
		return ActivityExecutionStatus.Executing;
	}
}
