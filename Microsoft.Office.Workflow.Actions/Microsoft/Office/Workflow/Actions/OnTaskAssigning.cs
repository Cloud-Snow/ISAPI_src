using System.Collections;
using System.ComponentModel;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(OfficeTaskChildValidator))]
[SRCategory(SR.Ids.OfficeTaskCategory)]
[SRDescription(SR.Ids.OnTaskAssigningDescription)]
public class OnTaskAssigning : SequenceActivity
{
	internal static DependencyProperty TaskHashtableProperty = DependencyProperty.Register("TaskHashtable", typeof(Hashtable), typeof(OnTaskAssigning));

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
