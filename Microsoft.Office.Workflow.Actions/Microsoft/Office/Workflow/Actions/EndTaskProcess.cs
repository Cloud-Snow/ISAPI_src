using System;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(OfficeTaskDescendantValidator))]
public class EndTaskProcess : Activity
{
	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		for (Activity activity = this; activity != null; activity = activity.Parent)
		{
			Type type = activity.GetType();
			if (typeof(OfficeTask).IsAssignableFrom(type) && activity is OfficeTask officeTask)
			{
				officeTask.EndTaskProcess();
				return ActivityExecutionStatus.Executing;
			}
		}
		return ActivityExecutionStatus.Closed;
	}
}
