using System;
using System.Collections;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(OnTaskAssigningDescendantValidator))]
public class SetTaskField : Activity
{
	public static DependencyProperty FieldNameProperty = DependencyProperty.Register("FieldName", typeof(string), typeof(SetTaskField));

	public static DependencyProperty FieldValueProperty = DependencyProperty.Register("FieldValue", typeof(object), typeof(SetTaskField));

	[SRDescription(SR.Ids.FieldValueDescription)]
	[ValidationOption(ValidationOption.Required)]
	public object FieldValue
	{
		get
		{
			return GetValue(FieldValueProperty);
		}
		set
		{
			SetValue(FieldValueProperty, value);
		}
	}

	[SRDescription(SR.Ids.FieldNameDescription)]
	[ValidationOption(ValidationOption.Required)]
	public string FieldName
	{
		get
		{
			return (string)GetValue(FieldNameProperty);
		}
		set
		{
			SetValue(FieldNameProperty, value);
		}
	}

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		Activity activity = this;
		Hashtable hashtable = null;
		while (activity != null)
		{
			Type type = activity.GetType();
			if (typeof(OnTaskAssigning).IsAssignableFrom(type) && activity is OnTaskAssigning onTaskAssigning)
			{
				hashtable = onTaskAssigning.TaskHashtable;
				break;
			}
			activity = activity.Parent;
		}
		if (hashtable != null)
		{
			hashtable[FieldName] = FieldValue;
		}
		return ActivityExecutionStatus.Closed;
	}
}
