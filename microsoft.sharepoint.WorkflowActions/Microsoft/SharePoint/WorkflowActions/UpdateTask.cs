using System;
using System.Collections;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Updates the specified properties of a task.</summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflowTask", true)]
[ToolboxBitmap(typeof(UpdateTask), "Resources.UpdateTask.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class UpdateTask : CallExternalMethodActivity
{
	public static DependencyProperty TaskIdProperty = DependencyProperty.Register("TaskId", typeof(Guid), typeof(UpdateTask));

	public static DependencyProperty TaskPropertiesProperty = DependencyProperty.Register("TaskProperties", typeof(SPWorkflowTaskProperties), typeof(UpdateTask), new PropertyMetadata(null, DependencyPropertyOptions.Default, GetTaskPropertiesPropertyValueOverride, null));

	/// <summary>Gets the name of the interface used to implement the activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(ITaskService);

	/// <summary>Gets the name of the interface method this activity implements.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string MethodName => "UpdateTask";

	/// <summary>Gets or sets the task ID assigned to the task by the workflow engine when it was created.</summary>
	[SRDescription("UTDescTaskId")]
	[ValidationOption(ValidationOption.Required)]
	public Guid TaskId
	{
		get
		{
			return (Guid)GetValue(TaskIdProperty);
		}
		set
		{
			SetValue(TaskIdProperty, value);
		}
	}

	/// <summary>Gets or sets a <see cref="T:Microsoft.SharePoint.Workflow.SPWorkflowTaskProperties" /> object you can use to specify the property values you want to set for the task you are updating.</summary>
	[SRDescription("MTDescTaskProperties")]
	[ValidationOption(ValidationOption.Required)]
	public SPWorkflowTaskProperties TaskProperties
	{
		get
		{
			return (SPWorkflowTaskProperties)GetValue(TaskPropertiesProperty);
		}
		set
		{
			SPWorkflowTaskProperties sPWorkflowTaskProperties = (SPWorkflowTaskProperties)GetValue(TaskPropertiesProperty);
			foreach (DictionaryEntry extendedProperty in value.ExtendedProperties)
			{
				sPWorkflowTaskProperties.ExtendedProperties[extendedProperty.Key] = extendedProperty.Value;
			}
			SetValue(TaskPropertiesProperty, sPWorkflowTaskProperties);
		}
	}

	public UpdateTask()
	{
		InterfaceType = typeof(ITaskService);
		MethodName = "UpdateTask";
	}

	private static object GetTaskPropertiesPropertyValueOverride(DependencyObject obj)
	{
		object obj2 = obj.GetValueBase(TaskPropertiesProperty);
		if (obj2 == null)
		{
			obj2 = new SPWorkflowTaskProperties();
			obj.SetValue(TaskPropertiesProperty, obj2);
		}
		return obj2;
	}

	protected override void OnMethodInvoking(EventArgs e)
	{
		base.ParameterBindings["taskId"].Value = TaskId;
		base.ParameterBindings["properties"].Value = TaskProperties;
	}
}
