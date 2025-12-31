using System;
using System.ComponentModel;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.SharePoint.WorkflowActions;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(CoerceActivityValidator))]
[ToolboxItem(false)]
public class CoerceDurationUnitActivity : CoerceActivity
{
	private static DependencyProperty ReturnValueProperty = DependencyProperty.Register("ReturnValue", typeof(DurationUnit), typeof(CoerceDurationUnitActivity));

	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[ValidationOption(ValidationOption.Required)]
	public DurationUnit ReturnValue
	{
		get
		{
			return (DurationUnit)GetValue(ReturnValueProperty);
		}
		set
		{
			SetValue(ReturnValueProperty, value);
		}
	}

	protected override void SetReturnValue(object obj)
	{
		ReturnValue = (DurationUnit)obj;
	}

	public static DurationUnit AsDurationUnit(WorkflowContext context, object val)
	{
		if (val != null)
		{
			string text = val as string;
			if (text == null)
			{
				text = val.ToString();
			}
			if (text != null)
			{
				try
				{
					return (DurationUnit)Enum.Parse(typeof(DurationUnit), text);
				}
				catch (ArgumentException)
				{
				}
			}
		}
		return DurationUnit.Day;
	}
}
