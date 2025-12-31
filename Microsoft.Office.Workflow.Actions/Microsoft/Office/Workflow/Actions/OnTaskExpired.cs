using System;
using System.Collections;
using System.ComponentModel;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(OfficeTaskChildValidator))]
[SRDescription(SR.Ids.OnTaskExpiredDescription)]
public class OnTaskExpired : SequenceActivity
{
	public static DependencyProperty TaskGuidProperty = DependencyProperty.Register("TaskGuid", typeof(Guid), typeof(OnTaskExpired));

	internal static DependencyProperty TaskHashtableProperty = DependencyProperty.Register("TaskHashtable", typeof(Hashtable), typeof(OnTaskExpired));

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
