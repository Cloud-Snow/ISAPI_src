using System;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Responds to the event Windows SharePoint Services raises when a task associated with the workflow is deleted.</summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflowTask", true)]
[ToolboxBitmap(typeof(OnTaskDeleted), "Resources.OnTaskDeleted.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class OnTaskDeleted : HandleExternalEventActivity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnTaskDeleted.TaskId" /> property.</summary>
	public static DependencyProperty TaskIdProperty = DependencyProperty.Register("TaskId", typeof(Guid), typeof(OnTaskDeleted));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnTaskDeleted.Executor" /> property.</summary>
	public static DependencyProperty ExecutorProperty = DependencyProperty.Register("Executor", typeof(string), typeof(OnTaskDeleted));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnTaskDeleted.AfterProperties" /> property.</summary>
	public static DependencyProperty AfterPropertiesProperty = DependencyProperty.Register("AfterProperties", typeof(SPWorkflowTaskProperties), typeof(OnTaskDeleted));

	/// <summary>Gets the interface used to implement this activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(ITaskService);

	/// <summary>Gets the event that invokes this activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string EventName => "OnTaskDeleted";

	/// <summary>Gets or sets the task ID of the task that was deleted.</summary>
	[SRDescription("OTDDescTaskId")]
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

	/// <summary>Gets or sets the user ID of the user who executed the event.</summary>
	[SRDescription("OTDDescExecutor")]
	[ValidationOption(ValidationOption.Required)]
	public string Executor
	{
		get
		{
			return (string)GetValue(ExecutorProperty);
		}
		set
		{
			SetValue(ExecutorProperty, value);
		}
	}

	/// <summary>Gets or sets an <see cref="T:Microsoft.SharePoint.Workflow.SPWorkflowTaskProperties" /> object that contains the current task property values for any properties that were deleted. This includes custom data stored in the Hashtable object returned by the <see cref="P:Microsoft.SharePoint.Workflow.SPWorkflowTaskProperties.ExtendedProperties" /> property.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[ValidationOption(ValidationOption.Optional)]
	public SPWorkflowTaskProperties AfterProperties
	{
		get
		{
			return (SPWorkflowTaskProperties)GetValue(AfterPropertiesProperty);
		}
		set
		{
			SetValue(AfterPropertiesProperty, value);
		}
	}

	public OnTaskDeleted()
	{
		InterfaceType = typeof(ITaskService);
		EventName = "OnTaskDeleted";
	}

	protected override void OnInvoked(EventArgs e)
	{
		SPTaskServiceEventArgs e2 = (SPTaskServiceEventArgs)e;
		TaskId = e2.taskId;
		Executor = e2.executor;
		AfterProperties = e2.afterProperties;
	}
}
