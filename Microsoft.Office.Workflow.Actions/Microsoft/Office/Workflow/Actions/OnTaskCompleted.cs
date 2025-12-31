using System;
using System.Collections;
using System.ComponentModel;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(OfficeTaskChildValidator))]
[SRCategory(SR.Ids.OfficeTaskCategory)]
[SRDescription(SR.Ids.OnTaskCompletedDescription)]
public class OnTaskCompleted : SequenceActivity
{
	internal static DependencyProperty TaskHashtableProperty = DependencyProperty.Register("TaskHashtable", typeof(Hashtable), typeof(OnTaskCompleted));

	public static DependencyProperty TaskGuidProperty = DependencyProperty.Register("TaskGuid", typeof(Guid), typeof(OnTaskCompleted));

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[ValidationOption(ValidationOption.Optional)]
	public Guid TaskGuid
	{
		get
		{
			return (Guid)GetValue(TaskGuidProperty);
		}
		set
		{
			SetValue(TaskGuidProperty, value);
		}
	}

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[ValidationOption(ValidationOption.Optional)]
	public Hashtable TaskHashtable
	{
		get
		{
			return (Hashtable)GetValue(TaskHashtableProperty);
		}
		set
		{
			SetValue(TaskHashtableProperty, value);
		}
	}
}
