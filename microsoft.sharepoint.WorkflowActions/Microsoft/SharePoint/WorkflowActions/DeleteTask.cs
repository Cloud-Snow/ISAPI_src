using System;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Deletes a Windows SharePoint Services task.</summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflowTask", true)]
[ToolboxBitmap(typeof(DeleteTask), "Resources.DeleteTask.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class DeleteTask : CallExternalMethodActivity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.DeleteTask.TaskId" /> property.</summary>
	public static DependencyProperty TaskIdProperty = DependencyProperty.Register("TaskId", typeof(Guid), typeof(DeleteTask));

	/// <summary>Gets the interface used to implement the activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(ITaskService);

	/// <summary>Gets the name of the interface method this activity implements.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string MethodName => "DeleteTask";

	/// <summary>Specifies the task ID of the task to delete.</summary>
	[SRDescription("DTDescTaskId")]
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

	public DeleteTask()
	{
		InterfaceType = typeof(ITaskService);
		MethodName = "DeleteTask";
	}

	protected override void OnMethodInvoking(EventArgs e)
	{
		base.ParameterBindings["taskId"].Value = TaskId;
	}
}
