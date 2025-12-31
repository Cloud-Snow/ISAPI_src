using System;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(TaskGuidAndOnTaskCompletedDescendantValidator))]
public class InsertTask : Activity
{
	public static DependencyProperty UserProperty = DependencyProperty.Register("User", typeof(string), typeof(InsertTask));

	[SRDescription(SR.Ids.UserNameDescription)]
	[ValidationOption(ValidationOption.Required)]
	public string User
	{
		get
		{
			return (string)GetValue(UserProperty);
		}
		set
		{
			SetValue(UserProperty, value);
		}
	}

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		Guid taskGuid = Guid.Empty;
		OfficeTaskHelper.GatherTaskGuidAndOfficeTask(this, out taskGuid)?.InsertTask(taskGuid, User);
		return ActivityExecutionStatus.Closed;
	}
}
