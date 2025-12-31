using System;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Marks a Windows SharePoint Services task as completed.</summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflowTask", true)]
[ToolboxBitmap(typeof(CompleteTask), "Resources.CompleteTask.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class CompleteTask : CallExternalMethodActivity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.CompleteTask.TaskId" /> property. </summary>
	public static DependencyProperty TaskIdProperty = DependencyProperty.Register("TaskId", typeof(Guid), typeof(CompleteTask));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.CompleteTask.TaskOutcome" /> property. </summary>
	public static DependencyProperty TaskOutcomeProperty = DependencyProperty.Register("TaskOutcome", typeof(string), typeof(CompleteTask));

	/// <summary>Gets the interface used to implement the activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(ITaskService);

	/// <summary>Gets the interface method this activity implements.</summary>
	/// <returns>A String representing the interface method name.</returns>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string MethodName => "CompleteTask";

	/// <summary>Gets or sets the GUID of the task to complete.</summary>
	[SRDescription("CTDescTaskId")]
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

	[SRDescription("CTDescOutcome")]
	[ValidationOption(ValidationOption.Required)]
	public string TaskOutcome
	{
		get
		{
			return (string)GetValue(TaskOutcomeProperty);
		}
		set
		{
			SetValue(TaskOutcomeProperty, value);
		}
	}

	public CompleteTask()
	{
		InterfaceType = typeof(ITaskService);
		MethodName = "CompleteTask";
	}

	protected override void OnMethodInvoking(EventArgs e)
	{
		base.ParameterBindings["taskId"].Value = TaskId;
		base.ParameterBindings["taskOutcome"].Value = TaskOutcome;
	}
}
