using System;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Rolls a workflow task back to its last accepted state.</summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflowTask", true)]
[ToolboxBitmap(typeof(RollbackTask), "Resources.RollbackTask.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class RollbackTask : CallExternalMethodActivity
{
	/// <summary>The DependencyProperty object that promotes the P:Microsoft.SharePoint.WorkflowActions.RollbackTask.TaskId property.</summary>
	public static DependencyProperty TaskIdProperty = DependencyProperty.Register("TaskId", typeof(Guid), typeof(RollbackTask));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.RollbackTask.Reason" /> property.</summary>
	public static DependencyProperty ReasonProperty = DependencyProperty.Register("Reason", typeof(string), typeof(RollbackTask));

	/// <summary>Gets the name of the declaring interface of the external method that is used to implement this activity.</summary>
	/// <returns>An InterfaceType object.</returns>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(ITaskService);

	/// <summary>Gets the name of the method that is called by this activity.</summary>
	/// <returns>The method name that is executed by the activity.</returns>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string MethodName => "RollbackTask";

	/// <summary>Gets or sets the identifier (ID) of the task to roll back.</summary>
	/// <returns>The internal ID of the Windows SharePoint Services 3.0 task list item. This ID is expressed as a GUID.</returns>
	[SRDescription("RTDescTaskId")]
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

	/// <summary>Gets or sets the text that can be used to log the reason why the workflow task was rolled back.</summary>
	/// <returns>The text that contains the reason that the workflow task was rolled back. </returns>
	[SRDescription("RTDescReason")]
	[ValidationOption(ValidationOption.Optional)]
	public string Reason
	{
		get
		{
			return (string)GetValue(ReasonProperty);
		}
		set
		{
			SetValue(ReasonProperty, value);
		}
	}

	/// <summary>Initializes a new instance of the RollbackTask class.</summary>
	public RollbackTask()
	{
		InterfaceType = typeof(ITaskService);
		MethodName = "RollbackTask";
	}

	protected override void OnMethodInvoking(EventArgs e)
	{
		base.ParameterBindings["taskId"].Value = TaskId;
		base.ParameterBindings["reason"].Value = Reason;
	}
}
