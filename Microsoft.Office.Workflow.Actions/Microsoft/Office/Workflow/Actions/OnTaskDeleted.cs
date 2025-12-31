using System.Collections;
using System.ComponentModel;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(OfficeTaskChildValidator))]
[SRDescription(SR.Ids.OnTaskDeletedDescription)]
public class OnTaskDeleted : SequenceActivity
{
	internal static DependencyProperty TaskHashtableProperty = DependencyProperty.Register("TaskHashtable", typeof(Hashtable), typeof(OnTaskDeleted));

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
